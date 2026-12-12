"""业务逻辑：解析、匹配、人工审核、聚合汇总、导出数据准备。"""
import re
from collections import OrderedDict, defaultdict
from datetime import datetime
from pathlib import Path

from .config import CATEGORY_ORDER, EXAMPLE_MAPPING_FILE, EXAMPLE_MAPPING_SHEET, UNKNOWN_CATEGORY_ORDER
from .db import connect, get_setting, now, set_setting
from .excel_io import read_matrix, sheet_names
from .parsing import guess_file_meta, infer_major, parse_detail_file, parse_mapping_matrix


def get_year():
    value = get_setting("year", "")
    return int(value) if str(value).isdigit() else None


def set_year(year):
    text = str(year).strip()
    if not re.fullmatch(r"\d{4}", text):
        raise ValueError("汇总年份必须是四位数字，例如 2026")
    set_setting("year", text)
    return int(text)


def list_files():
    with connect() as conn:
        return [dict(r) for r in conn.execute("SELECT * FROM import_files ORDER BY id")]


def upsert_uploaded_file(rel_path, saved_path, original_name):
    rel_path = str(rel_path).replace("\\", "/").lstrip("/")
    category, month, note = guess_file_meta(original_name)
    with connect() as conn:
        existing = conn.execute("SELECT * FROM import_files WHERE rel_path=?", (rel_path,)).fetchone()
        if existing:
            conn.execute(
                "UPDATE import_files SET file_name=?, category=?, month=?, read_status=?, note=?, uploaded_at=? WHERE id=?",
                (original_name, category, month, "待解析", note, now(), existing["id"]),
            )
            file_id = existing["id"]
        else:
            cur = conn.execute(
                "INSERT INTO import_files(rel_path,file_name,category,month,selected,read_status,note,uploaded_at) "
                "VALUES(?,?,?,?,1,'待解析',?,?)",
                (rel_path, original_name, category, month, note, now()),
            )
            file_id = cur.lastrowid
        row = conn.execute("SELECT * FROM import_files WHERE id=?", (file_id,)).fetchone()
        return dict(row)


def update_file(file_id, changes):
    """局部更新：只改前端真正改动的那一个字段，避免批量回写造成的误全选。"""
    with connect() as conn:
        row = conn.execute("SELECT * FROM import_files WHERE id=?", (file_id,)).fetchone()
        if not row:
            raise ValueError("文件不存在或已被删除")
        category = changes.get("category", row["category"])
        month = changes.get("month", row["month"])
        selected = changes.get("selected", row["selected"])
        if month not in (None, ""):
            month = int(month)
            if not 1 <= month <= 12:
                raise ValueError("月份必须是 1-12 的数字")
        else:
            month = None
        conn.execute(
            "UPDATE import_files SET category=?, month=?, selected=? WHERE id=?",
            (category or "", month, 1 if selected else 0, file_id),
        )
        return dict(conn.execute("SELECT * FROM import_files WHERE id=?", (file_id,)).fetchone())


def delete_file(file_id):
    with connect() as conn:
        row = conn.execute("SELECT rel_path FROM import_files WHERE id=?", (file_id,)).fetchone()
        conn.execute("DELETE FROM import_files WHERE id=?", (file_id,))
    if row:
        try:
            from .config import UPLOAD_DIR
            target = UPLOAD_DIR / row["rel_path"]
            if target.is_file():
                target.unlink()
        except OSError:
            pass


def parse_selected_files():
    """按钮1：读取勾选文件，重建明细汇总数据。"""
    year = get_year()
    if not year:
        raise ValueError("请先在页面顶部填写汇总年份")
    files = [f for f in list_files() if f["selected"]]
    if not files:
        raise ValueError("请至少勾选一个导入文件")

    from .config import UPLOAD_DIR

    details, warnings, file_reports = [], [], []
    for f in files:
        path = UPLOAD_DIR / f["rel_path"]
        if not path.is_file():
            warnings.append(f"{f['file_name']}：本地副本不存在，请重新导入")
            with connect() as conn:
                conn.execute(
                    "UPDATE import_files SET read_status='读取失败', note=? WHERE id=?",
                    ("本地副本不存在，请重新导入", f["id"]),
                )
            continue
        try:
            matrix = read_matrix(path)
            rows, file_warnings = parse_detail_file(matrix, f["category"], f["month"])
            for row in rows:
                details.append({
                    "year": year,
                    "month": row["month"],
                    "period": f"{year}-{row['month']:02d}",
                    "category": row["category"],
                    "subject": row["subject"],
                    "amount": round(row["amount"], 2),
                    "source_file": f["file_name"],
                })
            warnings.extend(f"{f['file_name']}：{w}" for w in file_warnings)
            status = "读取成功" if rows else "读取成功（无明细）"
            note = f"提取 {len(rows)} 行" + (f"；{len(file_warnings)} 条提示" if file_warnings else "")
        except Exception as exc:  # 单张表失败不影响其他表
            status, note = "读取失败", str(exc)
            warnings.append(f"{f['file_name']}：{exc}")
        with connect() as conn:
            conn.execute(
                "UPDATE import_files SET read_status=?, note=? WHERE id=?", (status, note, f["id"])
            )
        file_reports.append({"file": f["file_name"], "status": status, "count": len(details)})

    dup_count = 0
    counter = defaultdict(int)
    for d in details:
        counter[(d["period"], d["category"], d["subject"])] += 1
    dup_count = sum(1 for v in counter.values() if v > 1)
    if dup_count:
        warnings.append(f"发现 {dup_count} 组「期间+费用类别+明细科目」重复，请检查是否重复导入了合并表与单月表")

    batch_id = datetime.now().strftime("%Y%m%d%H%M%S")
    with connect() as conn:
        conn.execute("DELETE FROM details")
        conn.executemany(
            "INSERT INTO details(batch_id,year,month,period,category,subject,amount,source_file,status,created_at) "
            "VALUES(?,?,?,?,?,?,?,?,'pending',?)",
            [(batch_id, d["year"], d["month"], d["period"], d["category"],
              d["subject"], d["amount"], d["source_file"], now()) for d in details],
        )
    return {"count": len(details), "duplicate_groups": dup_count,
            "warnings": warnings, "file_reports": file_reports}


def detail_rows(limit=None, status=None):
    sql = "SELECT * FROM details"
    args = []
    if status:
        sql += " WHERE status=?"
        args.append(status)
    sql += " ORDER BY period, category, subject, id"
    if limit:
        sql += " LIMIT ?"
        args.append(limit)
    with connect() as conn:
        return [dict(r) for r in conn.execute(sql, args)]


def list_mappings():
    with connect() as conn:
        return [dict(r) for r in conn.execute("SELECT * FROM mappings ORDER BY id")]


def mapping_index():
    return {m["subject"]: m for m in list_mappings()}


def refresh_mapping_from_details():
    """按钮1之后执行：把明细里有、映射表里没有的科目补成待填分类行。

    只新增缺失行，不删除、不覆盖用户已经填好的手工表分类。
    """
    with connect() as conn:
        subjects = [r["subject"] for r in conn.execute("SELECT DISTINCT subject FROM details ORDER BY subject")]
        existing = {r["subject"] for r in conn.execute("SELECT subject FROM mappings")}
        missing = [s for s in subjects if s not in existing]
        for subject in missing:
            conn.execute(
                "INSERT INTO mappings(subject,class_name,major,source,created_at) VALUES(?,?,?,'refresh',?)",
                (subject, "", infer_major(subject), now()),
            )
    return {"added": len(missing), "missing": missing}


def mapping_gaps():
    """列出参与汇总时被手工分类卡住的科目：未建规则或规则未填分类名称。"""
    with connect() as conn:
        rows = conn.execute(
            "SELECT d.subject, MAX(d.category) AS category, COUNT(*) AS row_count, "
            "SUM(d.amount) AS amount FROM details d "
            "LEFT JOIN mappings m ON d.subject = m.subject "
            "WHERE m.id IS NULL OR m.class_name IS NULL OR TRIM(m.class_name) = '' "
            "GROUP BY d.subject ORDER BY d.subject"
        ).fetchall()
    return [{
        "subject": r["subject"],
        "category": r["category"] or "",
        "row_count": r["row_count"],
        "amount": round(r["amount"] or 0, 2),
    } for r in rows]


def import_mappings(matrix, mode="append"):
    rows, conflicts, skipped = parse_mapping_matrix(matrix)
    with connect() as conn:
        if mode == "overwrite":
            conn.execute("DELETE FROM mappings")
        added = updated = 0
        for row in rows:
            existing = conn.execute("SELECT id FROM mappings WHERE subject=?", (row["subject"],)).fetchone()
            if existing:
                conn.execute(
                    "UPDATE mappings SET class_name=?, major=?, source='import', created_at=? WHERE id=?",
                    (row["class_name"], row["major"], now(), existing["id"]),
                )
                updated += 1
            else:
                conn.execute(
                    "INSERT INTO mappings(subject,class_name,major,source,created_at) VALUES(?,?,?,'import',?)",
                    (row["subject"], row["class_name"], row["major"], now()),
                )
                added += 1
    return {"added": added, "updated": updated, "conflicts": conflicts, "skipped": skipped}


def load_example_mapping():
    if not EXAMPLE_MAPPING_FILE.is_file():
        raise ValueError(f"示例映射表不存在：{EXAMPLE_MAPPING_FILE}")
    names = sheet_names(EXAMPLE_MAPPING_FILE)
    sheet = EXAMPLE_MAPPING_SHEET if EXAMPLE_MAPPING_SHEET in names else None
    matrix = read_matrix(EXAMPLE_MAPPING_FILE, sheet_name=sheet)
    result = import_mappings(matrix, mode="overwrite")
    result["sheet"] = sheet or names[0]
    return result


def add_mapping(subject, class_name, major):
    subject, class_name = str(subject).strip(), str(class_name).strip()
    if not subject or not class_name:
        raise ValueError("明细科目与手工表分类名称不能为空")
    major = str(major).strip() or infer_major(subject)
    with connect() as conn:
        existing = conn.execute("SELECT id FROM mappings WHERE subject=?", (subject,)).fetchone()
        if existing:
            conn.execute(
                "UPDATE mappings SET class_name=?, major=?, source='manual', created_at=? WHERE id=?",
                (class_name, major, now(), existing["id"]),
            )
        else:
            conn.execute(
                "INSERT INTO mappings(subject,class_name,major,source,created_at) VALUES(?,?,?,'manual',?)",
                (subject, class_name, major, now()),
            )
        return dict(conn.execute("SELECT * FROM mappings WHERE subject=?", (subject,)).fetchone())


def update_mapping(mapping_id, changes):
    """映射弹窗里的逐格编辑：只更新传进来的字段，支持科目/分类/大类改名。"""
    with connect() as conn:
        row = conn.execute("SELECT * FROM mappings WHERE id=?", (mapping_id,)).fetchone()
        if not row:
            raise ValueError("映射规则不存在或已被删除")
        subject = str(changes.get("subject", row["subject"])).strip()
        class_name = str(changes.get("class_name", row["class_name"])).strip()
        major = str(changes.get("major", row["major"])).strip()
        if not subject:
            raise ValueError("明细科目不能为空")
        duplicate = conn.execute(
            "SELECT id FROM mappings WHERE subject=? AND id<>?", (subject, mapping_id)
        ).fetchone()
        if duplicate:
            raise ValueError(f"明细科目已存在：{subject}")
        conn.execute(
            "UPDATE mappings SET subject=?, class_name=?, major=?, source='manual', created_at=? WHERE id=?",
            (subject, class_name, major, now(), mapping_id),
        )
        return dict(conn.execute("SELECT * FROM mappings WHERE id=?", (mapping_id,)).fetchone())


def delete_mapping(mapping_id):
    with connect() as conn:
        conn.execute("DELETE FROM mappings WHERE id=?", (mapping_id,))


def preset_source_rows():
    """返回固定模版规则：优先用户已保存的 preset_mappings，否则退回内置 Sheet3。"""
    with connect() as conn:
        saved = [dict(r) for r in conn.execute(
            "SELECT subject,class_name,major FROM preset_mappings ORDER BY id")]
    if saved:
        return saved, "saved"
    if not EXAMPLE_MAPPING_FILE.is_file():
        raise ValueError(f"内置固定模版不存在：{EXAMPLE_MAPPING_FILE}")
    names = sheet_names(EXAMPLE_MAPPING_FILE)
    sheet = EXAMPLE_MAPPING_SHEET if EXAMPLE_MAPPING_SHEET in names else None
    matrix = read_matrix(EXAMPLE_MAPPING_FILE, sheet_name=sheet)
    rows, conflicts, skipped = parse_mapping_matrix(matrix)
    return [{"subject": r["subject"], "class_name": r["class_name"], "major": r["major"]}
            for r in rows], "builtin"


def apply_preset():
    """加载固定模版：按明细科目把模版规则并入当前映射表，保留模版未涉及的科目。"""
    rows, source = preset_source_rows()
    with connect() as conn:
        existing = {r["subject"]: r["id"] for r in conn.execute("SELECT subject,id FROM mappings")}
        added = updated = 0
        for r in rows:
            subject = r["subject"]
            if subject in existing:
                conn.execute(
                    "UPDATE mappings SET class_name=?,major=?,source='preset',created_at=? WHERE id=?",
                    (r["class_name"], r["major"], now(), existing[subject]),
                )
                updated += 1
            else:
                conn.execute(
                    "INSERT INTO mappings(subject,class_name,major,source,created_at) VALUES(?,?,?,'preset',?)",
                    (subject, r["class_name"], r["major"], now()),
                )
                added += 1
    return {"added": added, "updated": updated, "total": len(rows), "source": source}


def save_preset(rows):
    """保存固定模版：以当前映射表里有科目+分类的行为准，整表覆盖 preset_mappings。"""
    cleaned, seen = [], set()
    for raw in rows:
        subject = str(raw.get("subject", "")).strip()
        class_name = str(raw.get("class_name", "")).strip()
        major = str(raw.get("major", "")).strip()
        if not subject or not class_name or subject in seen:
            continue  # 空分类行不入模版
        seen.add(subject)
        cleaned.append((subject, class_name, major or infer_major(subject)))
    with connect() as conn:
        conn.execute("DELETE FROM preset_mappings")
        conn.executemany(
            "INSERT INTO preset_mappings(subject,class_name,major,saved_at) VALUES(?,?,?,?)",
            [(s, c, m, now()) for s, c, m in cleaned],
        )
    return {"saved": len(cleaned)}


def preset_info():
    rows, source = preset_source_rows()
    return {"count": len(rows), "source": source, "rows": rows}


def save_all_mappings(rows):
    """手工分类弹窗「完成」时整体落库：以提交的完整清单全量替换映射表。

    前端已完成空值校验；这里再做一次服务端校验防止绕过。全量重建而非按 id 增量，
    避免出现「已被删除的旧 id 再次提交时 UPDATE 影响 0 行」的丢失问题。
    其他表都按明细科目文本关联映射，不依赖映射行的 id，故重建安全。
    """
    cleaned, seen = [], set()
    for raw in rows:
        subject = str(raw.get("subject", "")).strip()
        class_name = str(raw.get("class_name", "")).strip()
        major = str(raw.get("major", "")).strip()
        if not subject or not class_name:
            raise ValueError("明细科目与手工表分类均不能为空，请补全后再完成")
        if subject in seen:
            raise ValueError(f"明细科目重复：{subject}")
        seen.add(subject)
        cleaned.append((subject, class_name, major or infer_major(subject)))
    with connect() as conn:
        conn.execute("DELETE FROM mappings")
        conn.executemany(
            "INSERT INTO mappings(subject,class_name,major,source,created_at) VALUES(?,?,?,'manual',?)",
            [(s, c, m, now()) for s, c, m in cleaned],
        )
    return {"saved": len(cleaned)}


def match_details():
    """按钮3：精确文本匹配；人工审核过的行保持人工结果不被覆盖。"""
    idx = mapping_index()
    auto = manual = pending = 0
    with connect() as conn:
        rows = conn.execute("SELECT id,subject,status FROM details").fetchall()
        for row in rows:
            if row["status"] == "manual":
                manual += 1
                continue
            mapping = idx.get(row["subject"])
            if mapping and mapping["class_name"]:
                conn.execute(
                    "UPDATE details SET status='auto', class_name=?, major=? WHERE id=?",
                    (mapping["class_name"], mapping["major"], row["id"]),
                )
                auto += 1
            else:
                conn.execute(
                    "UPDATE details SET status='pending', class_name=NULL, major=NULL WHERE id=?",
                    (row["id"],),
                )
                pending += 1
    return {"auto": auto, "manual": manual, "pending": pending}


def review_details(ids, class_name, major, mode="existing"):
    class_name, major = str(class_name).strip(), str(major).strip()
    if not class_name:
        raise ValueError("请选择或填写手工表分类名称")
    if not ids:
        raise ValueError("请至少选择一条待审核数据")
    placeholders = ",".join("?" for _ in ids)
    applied = set()
    with connect() as conn:
        rows = conn.execute(f"SELECT subject FROM details WHERE id IN ({placeholders})", ids).fetchall()
        for row in rows:
            subject = row["subject"]
            if subject in applied:
                continue
            applied.add(subject)
            mapping = conn.execute("SELECT id FROM mappings WHERE subject=?", (subject,)).fetchone()
            if mapping:
                conn.execute(
                    "UPDATE mappings SET class_name=?, major=?, source='manual', created_at=? WHERE id=?",
                    (class_name, major, now(), mapping["id"]),
                )
            else:
                conn.execute(
                    "INSERT INTO mappings(subject,class_name,major,source,created_at) VALUES(?,?,?,'manual',?)",
                    (subject, class_name, major, now()),
                )
        # 同一明细科目的其他待审核行同步生效，避免重复手工操作
        for subject in applied:
            conn.execute(
                "UPDATE details SET status='manual', class_name=?, major=? "
                "WHERE subject=? AND status='pending'",
                (class_name, major, subject),
            )
        conn.execute(
            f"UPDATE details SET status='manual', class_name=?, major=? WHERE id IN ({placeholders})",
            [class_name, major, *ids],
        )
        total = conn.execute(
            "SELECT COUNT(*) AS n FROM details WHERE status='manual' AND class_name=? AND major=?",
            (class_name, major),
        ).fetchone()["n"]
    return {"reviewed": len(rows), "applied": total, "class_name": class_name, "major": major}


def aggregate():
    """按钮3：实时按当前映射表取手工分类，未填分类的明细自动隔离；序号不落库。"""
    with connect() as conn:
        rows = conn.execute(
            "SELECT d.*, m.class_name AS mapped_class, m.major AS mapped_major "
            "FROM details d JOIN mappings m ON d.subject = m.subject "
            "WHERE m.class_name IS NOT NULL AND TRIM(m.class_name) <> '' "
            "ORDER BY d.period, d.category, d.subject, d.id"
        ).fetchall()

    groups = OrderedDict()
    for row in rows:
        major = row["mapped_major"] or ""
        class_name = row["mapped_class"]
        key = (major, class_name)
        if key not in groups:
            groups[key] = {"major": major, "class_name": class_name,
                           "months": [0.0] * 12, "count": 0}
        groups[key]["months"][row["month"] - 1] += row["amount"]
        groups[key]["count"] += 1

    ordered = sorted(
        groups.values(),
        key=lambda g: (CATEGORY_ORDER.get(g["major"], UNKNOWN_CATEGORY_ORDER),
                       list(groups.keys()).index((g["major"], g["class_name"]))),
    )
    result = []
    sub_counter = defaultdict(int)
    prev_major = None
    major_idx = 0
    for group in ordered:
        if group["major"] != prev_major:
            major_idx += 1
            prev_major = group["major"]
        sub_counter[major_idx] += 1
        months = [round(v, 2) for v in group["months"]]
        result.append({
            "seq": f"{major_idx}.{sub_counter[major_idx]}",
            "major": group["major"],
            "class_name": group["class_name"],
            "year_total": round(sum(months), 2),
            "months": months,
            "count": group["count"],
        })
    return result


def summary_headers():
    return ["动态序号", "费用大类", "手工表分类名称", "年度合计"] + [f"{m}月" for m in range(1, 13)]


def summary_rows(data):
    total = [round(sum(r["months"][i] for r in data), 2) for i in range(12)]
    rows = [["合计", "", "", round(sum(total), 2)] + total]
    for r in data:
        rows.append([r["seq"], r["major"], r["class_name"], r["year_total"]]
                    + [v if v else "-" for v in r["months"]])
    # 合计行无数据的月份同样显示 "-"
    rows[0] = rows[0][:4] + [v if v else "-" for v in total]
    return rows


def mapping_class_index():
    """明细科目 → 手工表分类名称。优先当前映射表，缺失科目回退固定模版/内置映射。"""
    idx = {}
    try:
        for m in preset_source_rows()[0]:
            if m.get("subject") and m.get("class_name"):
                idx[m["subject"]] = m["class_name"]
    except Exception:
        pass  # 内置模版缺失时不影响明细导出
    for m in list_mappings():
        if m.get("subject"):
            idx[m["subject"]] = m.get("class_name") or ""
    return idx


def attach_mapping_class(rows):
    """给明细 dict 行附加 class_name（手工表分类名称 / 映射科目）。"""
    idx = mapping_class_index()
    out = []
    for d in rows:
        r = dict(d)
        r["class_name"] = idx.get(d.get("subject"), "") or ""
        out.append(r)
    return out


def detail_export_rows():
    idx = mapping_class_index()
    return [[d["year"], d["month"], d["period"], d["category"], d["subject"],
             idx.get(d.get("subject"), "") or "", d["amount"], d["source_file"]]
            for d in detail_rows()]


def review_export_rows():
    return [[d["year"], d["month"], d["period"], d["category"], d["subject"],
             d["amount"], d["source_file"]] for d in detail_rows(status="pending")]


def mapping_export_rows():
    return [[m["subject"], m["class_name"], m["major"]] for m in list_mappings()]


def state():
    details = detail_rows()
    status_count = defaultdict(int)
    for d in details:
        status_count[d["status"]] += 1
    gaps = mapping_gaps()
    preset = preset_info()
    return {
        "year": get_year() or "",
        "files": list_files(),
        "mappings": list_mappings(),
        "preset_count": preset["count"],
        "preset_source": preset["source"],
        "detail_count": len(details),
        "detail_preview": attach_mapping_class(detail_rows(limit=150)),
        "gaps": gaps,
        "gap_count": len(gaps),
        "status_count": dict(status_count),
        "summary": aggregate(),
    }
