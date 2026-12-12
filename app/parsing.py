"""散表解析器：按表头文字定位列，兼容单区块与多区块叠加的 Excel。"""
import re
from pathlib import Path

from .config import (
    CATEGORIES,
    CREDIT_KEYS,
    CURRENT_KEYS,
    DEBIT_KEYS,
    MONTH_KEYS,
    SUBJECT_KEYS,
    TITLE_KEYS,
    TOTAL_KEYS,
)


def compact(value):
    """用于表头/关键字比较：去掉所有空白与全角空格。"""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return re.sub(r"\s+", "", str(value).replace("\u3000", " ")).strip()


def raw_text(value):
    """用于明细科目等原文保留：只去掉换行与首尾空白。"""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).replace("\n", " ").replace("\u3000", " ").strip()


def has_any(text, keys):
    return any(key in text for key in keys)


def to_number(value):
    """返回 (数值, 提示)。#### 是显示宽度问题，直接读单元格真实数值。"""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value), None
    text = raw_text(value).replace(",", "").replace("，", "").replace("¥", "").replace("￥", "")
    if not text:
        return 0.0, None
    if text in ("#", "####", "***", "****"):
        return 0.0, "单元格显示为 ####，按数值 0 读取"
    try:
        return float(text), None
    except ValueError:
        return None, f"金额不是数值：{text}"


def guess_file_meta(filename):
    """从文件名解析费用类别与月份；解析不出来就留给人工在导入清单修正。"""
    stem = Path(str(filename)).stem
    category = next((c for c in CATEGORIES if c in stem), "")
    cleaned = re.sub(r"20\d{6}", "", stem)
    cleaned = re.sub(r"20\d{4}", "", cleaned)
    match = re.search(r"(?<!\d)(1[0-2]|[1-9])(?!\d)", cleaned)
    month = int(match.group(1)) if match else None
    notes = []
    if not category:
        notes.append("文件名未识别费用类别，请手动选择")
    if month is None:
        notes.append("文件名未识别月份，请手动填写")
    return category, month, "；".join(notes)


def _find_month_label(matrix, start, end):
    for r in range(start, min(end, start + 5)):
        row = matrix[r]
        for c, cell in enumerate(row):
            text = compact(cell)
            if not has_any(text, MONTH_KEYS):
                continue
            tail = text.split("月份")[-1].lstrip("：: =")
            m = re.match(r"^(20\d{2})?年?(\d{1,2})月?", tail)
            if m:
                return int(m.group(2))
            for nxt in row[c + 1: c + 4]:
                t = compact(nxt)
                if re.fullmatch(r"20\d{4}", t) and 1 <= int(t[4:]) <= 12:
                    return int(t[4:])
                if re.fullmatch(r"\d{1,2}月?", t) and 1 <= int(t.rstrip("月")) <= 12:
                    return int(t.rstrip("月"))
    return None


def _pick_debit_col(header_row, sub_row, subject_col):
    """在 借方/贷方 列序列里定位「本期发生额」的借方列，不读本年发生额。"""
    debits = [c for c, v in enumerate(sub_row) if compact(v) in DEBIT_KEYS]
    credits = [c for c, v in enumerate(sub_row) if compact(v) in CREDIT_KEYS]
    if not debits:
        return None
    pairs = []
    for d in debits:
        after = [c for c in credits if c > d]
        pairs.append((d, after[0] if after else d + 1))

    current_col = None
    for c, v in enumerate(header_row):
        if has_any(compact(v), CURRENT_KEYS):
            current_col = c
            break
    if current_col is not None:
        for left, right in pairs:
            if left <= current_col <= right:
                return left
    # 表头文字列错位时的兜底：标准对账单中第二组借贷方就是本期发生额
    return pairs[1][0] if len(pairs) > 1 else pairs[0][0]


def _category_from_title(matrix, start):
    text = raw_text(" ".join(str(v) for v in matrix[start] if v is not None))
    m = re.search(r"【(.+?)】", text)
    if not m:
        return ""
    name = compact(m.group(1))
    return next((c for c in CATEGORIES if c in name), name)


def extract_blocks(matrix):
    """拆出一张 sheet 内的多个对账区块，返回每块的表头列位置与明细行。"""
    title_rows = [i for i, row in enumerate(matrix) if has_any(compact(" ".join(map(str, row))), TITLE_KEYS)]
    bounds = []
    if title_rows:
        for i, start in enumerate(title_rows):
            end = title_rows[i + 1] if i + 1 < len(title_rows) else len(matrix)
            bounds.append((start, end))
    else:
        bounds.append((0, len(matrix)))

    blocks = []
    for start, end in bounds:
        header_idx = None
        subject_col = None
        for r in range(start, end):
            for c, v in enumerate(matrix[r]):
                if has_any(compact(v), SUBJECT_KEYS):
                    header_idx, subject_col = r, c
                    break
            if header_idx is not None:
                break
        if header_idx is None:
            continue

        sub_idx, debit_col = None, None
        for r in range(header_idx + 1, min(header_idx + 4, end)):
            if any(compact(v) in DEBIT_KEYS for v in matrix[r]):
                sub_idx = r
                break
        if sub_idx is None:
            continue
        debit_col = _pick_debit_col(matrix[header_idx], matrix[sub_idx], subject_col)
        if debit_col is None:
            continue

        rows = []
        for r in range(sub_idx + 1, end):
            row = matrix[r]
            subject = raw_text(row[subject_col]) if subject_col < len(row) else ""
            key = compact(subject)
            if not key:
                continue
            if has_any(key, TOTAL_KEYS) or has_any(key, TITLE_KEYS) or has_any(key, MONTH_KEYS):
                continue
            if key in ("NO", "明细科目", "公司：", "公司:", "单位（元）") or key.startswith("【"):
                continue
            if key.startswith("公司") or key.startswith("编制单位") or key.startswith("单位："):
                continue
            amount, warning = to_number(row[debit_col]) if debit_col < len(row) else (None, "缺少借方列")
            if amount is None:
                continue
            rows.append({"subject": subject, "amount": amount, "warning": warning})

        if rows:
            blocks.append({
                "category": _category_from_title(matrix, start),
                "month": _find_month_label(matrix, start, end),
                "rows": rows,
            })
    return blocks


def parse_detail_file(matrix, file_category, file_month):
    """解析一张散表；多类别/多月份叠加时以文件内区块表头为准。"""
    blocks = extract_blocks(matrix)
    categories = {b["category"] for b in blocks if b["category"]}
    months = {b["month"] for b in blocks if b["month"]}
    use_block_meta = len(blocks) > 1 or len(categories) > 1 or len(months) > 1

    result, warnings = [], []
    for block in blocks:
        # 文件名解析失败时，退回表内明确写出的类别/月份（不算自动推断）
        category = block["category"] if (use_block_meta or not file_category) and block["category"] else file_category
        month = block["month"] if (use_block_meta or not file_month) and block["month"] else file_month
        if not category or not month:
            warnings.append(f"区块无法确认费用类别/月份（原文：{block['category'] or '空'}/{block['month'] or '空'}），已跳过")
            continue
        for row in block["rows"]:
            if row["warning"]:
                warnings.append(f"{row['subject']}：{row['warning']}")
            result.append({
                "category": category,
                "month": month,
                "subject": row["subject"],
                "amount": row["amount"],
            })
    return result, warnings


def infer_major(subject):
    """映射表只有两列时，从明细科目文字推断费用大类。"""
    text = compact(subject)
    return next((c for c in CATEGORIES if c in text), "")


def parse_mapping_matrix(matrix):
    """解析映射表：明细科目 / 手工表分类名称 / 费用大类（第三列可缺省）。"""
    header_idx, subject_col, class_col, major_col = None, None, None, None
    for r in range(min(12, len(matrix))):
        row = matrix[r]
        for c, v in enumerate(row):
            text = compact(v)
            if has_any(text, SUBJECT_KEYS):
                header_idx, subject_col = r, c
                break
        if header_idx is None:
            continue
        row = matrix[header_idx]
        for c in range(subject_col + 1, len(row)):
            text = compact(row[c])
            if class_col is None and (has_any(text, ("手工表分类", "分类名称", "费用项目")) or text):
                class_col = c
            elif major_col is None and has_any(text, ("费用大类", "大类")):
                major_col = c
        if class_col is None:
            class_col = subject_col + 1
        break

    if header_idx is None:
        raise ValueError("未找到含「明细科目」的表头行")

    rows, conflicts, skipped = [], [], 0
    seen = {}
    for r in range(header_idx + 1, len(matrix)):
        row = matrix[r]
        subject = raw_text(row[subject_col]) if subject_col < len(row) else ""
        class_name = raw_text(row[class_col]) if class_col is not None and class_col < len(row) else ""
        major = raw_text(row[major_col]) if major_col is not None and major_col < len(row) else ""
        if not subject or not class_name:
            if subject or class_name:
                skipped += 1
            continue
        if compact(subject) in seen:
            conflicts.append(f"{subject}：已保留「{seen[compact(subject)]}」，忽略「{class_name}」")
            continue
        seen[compact(subject)] = class_name
        rows.append({
            "subject": subject,
            "class_name": class_name,
            "major": major or infer_major(subject),
        })
    return rows, conflicts, skipped
