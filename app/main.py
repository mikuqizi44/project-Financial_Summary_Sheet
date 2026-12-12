"""本地单页面服务：所有接口都走本机，页面刷新后状态从 SQLite 恢复。"""
import re
import shutil
from pathlib import Path

from fastapi import FastAPI, File, Form, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from . import services
from .config import SUPPORTED_SUFFIXES, STATIC_DIR, STORAGE_DIR, UPLOAD_DIR
from .db import init_db
from .excel_io import read_matrix, write_table

init_db()
app = FastAPI(title="创振财务工作台", docs_url="/api/docs")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

EXPORT_DIR = STORAGE_DIR / "exports"
TMP_DIR = STORAGE_DIR / "tmp"
for folder in (EXPORT_DIR, TMP_DIR, UPLOAD_DIR):
    folder.mkdir(parents=True, exist_ok=True)


def ok(**payload):
    return JSONResponse({"ok": True, **payload})


def fail(message, code=400):
    return JSONResponse({"ok": False, "message": str(message)}, status_code=code)


@app.get("/")
def home():
    """工作台首页：左侧固定导航 + 五个制作模块。"""
    return FileResponse(STATIC_DIR / "workbench.html")


@app.get("/expenses")
def expenses():
    """费用明细汇总工具。"""
    return FileResponse(STATIC_DIR / "index.html")


@app.get("/reports")
def reports():
    """财务报表批量汇总工具（资产负债表 / 损益表）。"""
    return FileResponse(STATIC_DIR / "reports" / "index.html")


@app.get("/api/state")
def api_state():
    return ok(state=services.state())


@app.post("/api/settings/year")
def api_set_year(body: dict):
    try:
        return ok(year=services.set_year(body.get("year", "")))
    except ValueError as exc:
        return fail(exc)


# ---------------- 文件导入 ----------------
def fix_filename(name):
    """兼容部分 Windows 客户端把中文文件名按 GBK 放进 multipart 的情况。"""
    name = str(name or "")
    if all(ord(ch) < 128 for ch in name):
        return name
    for decoder in ("utf-8", "gbk"):
        try:
            return name.encode("latin-1").decode(decoder)
        except (UnicodeEncodeError, UnicodeDecodeError):
            continue
    return name


def safe_rel_path(filename):
    name = fix_filename(filename).replace("\\", "/")
    name = re.sub(r"^[A-Za-z]:/", "", name).lstrip("/")
    parts = [p for p in name.split("/") if p not in ("", ".", "..")]
    return "/".join(parts)


@app.post("/api/import/files")
def api_import_files(files: list[UploadFile] = File(...)):
    saved, skipped = [], []
    for upload in files:
        rel = safe_rel_path(upload.filename)
        suffix = Path(rel).suffix.lower()
        base = Path(rel).name
        original_name = fix_filename(upload.filename).split("/")[-1].split("\\")[-1]
        if not rel or suffix not in SUPPORTED_SUFFIXES or base.startswith("~$"):
            skipped.append(rel or base)
            continue
        target = UPLOAD_DIR / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        with target.open("wb") as out:
            shutil.copyfileobj(upload.file, out)
        saved.append(services.upsert_uploaded_file(rel, target, original_name or base))
    return ok(files=saved, skipped=skipped)


@app.put("/api/files/{file_id}")
def api_update_file(file_id: int, body: dict):
    try:
        return ok(file=services.update_file(file_id, body))
    except (ValueError, TypeError) as exc:
        return fail(exc)


@app.delete("/api/files/{file_id}")
def api_delete_file(file_id: int):
    services.delete_file(file_id)
    return ok()


# ---------------- 按钮1：解析明细 ----------------
@app.post("/api/parse")
def api_parse():
    try:
        return ok(**services.parse_selected_files())
    except ValueError as exc:
        return fail(exc)


@app.get("/api/export/details")
def api_export_details():
    path = EXPORT_DIR / "明细汇总表.xlsx"
    write_table(
        path,
        ["年份", "月份", "期间(YYYY-MM)", "费用类别", "明细科目", "映射科目（手工表分类）", "本期发生额_借方", "源文件名称"],
        services.detail_export_rows(),
        money_cols=(7,),
        widths=(10, 8, 16, 14, 48, 30, 18, 24),
    )
    return FileResponse(path, filename="不含手工分类月费汇总表.xlsx")


# ---------------- 按钮2：映射表 ----------------
@app.post("/api/mappings/import")
def api_import_mappings(file: UploadFile = File(...), mode: str = Form("append"), sheet: str = Form("")):
    temp = TMP_DIR / f"mapping_{Path(file.filename).name}"
    with temp.open("wb") as out:
        shutil.copyfileobj(file.file, out)
    try:
        matrix = read_matrix(temp, sheet_name=sheet.strip() or None)
        result = services.import_mappings(matrix, mode=mode)
        return ok(**result)
    except Exception as exc:
        return fail(exc)
    finally:
        temp.unlink(missing_ok=True)


@app.post("/api/mappings/refresh")
def api_refresh_mapping():
    try:
        return ok(**services.refresh_mapping_from_details())
    except Exception as exc:
        return fail(exc)


@app.post("/api/mappings/load-example")
def api_load_example_mapping():
    try:
        return ok(**services.load_example_mapping())
    except Exception as exc:
        return fail(exc)


@app.get("/api/mappings")
def api_mappings():
    return ok(mappings=services.list_mappings())


@app.post("/api/mappings")
def api_add_mapping(body: dict):
    try:
        return ok(mapping=services.add_mapping(body.get("subject"), body.get("class_name"), body.get("major")))
    except ValueError as exc:
        return fail(exc)


@app.put("/api/mappings/{mapping_id}")
def api_update_mapping(mapping_id: int, body: dict):
    try:
        return ok(mapping=services.update_mapping(mapping_id, body))
    except Exception as exc:
        return fail(exc)


@app.delete("/api/mappings/{mapping_id}")
def api_delete_mapping(mapping_id: int):
    services.delete_mapping(mapping_id)
    return ok()


@app.post("/api/mappings/save-all")
def api_save_all_mappings(body: dict):
    """弹窗「完成」：提交完整映射清单，服务端二次校验后整体替换。"""
    try:
        return ok(**services.save_all_mappings(body.get("rows", [])))
    except ValueError as exc:
        return fail(exc)


# ---------------- 固定模版 ----------------
@app.get("/api/preset")
def api_preset_info():
    try:
        return ok(**services.preset_info())
    except Exception as exc:
        return fail(exc)


@app.post("/api/preset/apply")
def api_preset_apply():
    """加载固定模版：把模版规则并入当前映射表，多余科目保留。"""
    try:
        return ok(**services.apply_preset())
    except Exception as exc:
        return fail(exc)


@app.post("/api/preset/save")
def api_preset_save(body: dict):
    """保存固定模版：把当前映射表（有科目+分类的行）存为可复用的模版。"""
    try:
        return ok(**services.save_preset(body.get("rows", [])))
    except Exception as exc:
        return fail(exc)


@app.get("/api/export/mappings")
def api_export_mappings():
    path = EXPORT_DIR / "科目-手工分类映射表.xlsx"
    write_table(
        path,
        ["明细科目（精确匹配文本）", "手工表分类名称（费用项目名称）", "费用大类"],
        services.mapping_export_rows(),
        widths=(48, 32, 14),
    )
    return FileResponse(path, filename="科目-手工分类映射表.xlsx")


@app.get("/api/export/mapping-template")
def api_export_mapping_template():
    """可下载、可离线填写、可再批量导入的映射表模板。"""
    path = EXPORT_DIR / "映射表模板.xlsx"
    write_table(
        path,
        ["明细科目", "手工表分类", "费用大类"],
        services.mapping_export_rows(),
        widths=(48, 32, 16),
    )
    return FileResponse(path, filename="映射表模板.xlsx")


# ---------------- 旧接口保留：匹配 + 人工池（页面已不再使用） ----------------
@app.post("/api/match")
def api_match():
    try:
        return ok(**services.match_details())
    except Exception as exc:
        return fail(exc)


@app.get("/api/export/review")
def api_export_review():
    path = EXPORT_DIR / "待人工分类清单.xlsx"
    write_table(
        path,
        ["年份", "月份", "期间(YYYY-MM)", "费用类别", "明细科目", "本期发生额_借方", "源文件名"],
        services.review_export_rows(),
        money_cols=(6,),
        widths=(10, 8, 16, 14, 48, 18, 24),
    )
    return FileResponse(path, filename="待人工分类清单.xlsx")


@app.post("/api/review/single")
def api_review_single(body: dict):
    try:
        return ok(**services.review_details(
            [int(body["detail_id"])], body.get("class_name", ""), body.get("major", "")
        ))
    except (ValueError, KeyError, TypeError) as exc:
        return fail(exc)


@app.post("/api/review/batch")
def api_review_batch(body: dict):
    try:
        ids = [int(i) for i in body.get("ids", [])]
        return ok(**services.review_details(ids, body.get("class_name", ""), body.get("major", "")))
    except (ValueError, TypeError) as exc:
        return fail(exc)


# ---------------- 按钮4：汇总 ----------------
@app.get("/api/summary")
def api_summary():
    return ok(summary=services.aggregate(), headers=services.summary_headers())


@app.get("/api/export/summary")
def api_export_summary():
    gaps = services.mapping_gaps()
    if gaps:
        return JSONResponse({
            "ok": False,
            "code": "MAPPING_INCOMPLETE",
            "message": f"还有 {len(gaps)} 个明细科目没有手工表分类，请先点【刷新手工表分类】补全后再导出",
            "gaps": gaps,
        }, status_code=409)
    data = services.aggregate()
    path = EXPORT_DIR / "费用汇总表.xlsx"
    write_table(
        path,
        services.summary_headers(),
        services.summary_rows(data),
        money_cols=tuple(range(4, 16)),
        widths=(12, 14, 26, 16) + (12,) * 12,
        total_row_index=0,
    )
    return FileResponse(path, filename="费用汇总表.xlsx")
