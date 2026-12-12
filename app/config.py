"""集中配置：新增费用大类、调整表头关键词时只改这里。"""
import sys
from pathlib import Path

# 打包后（PyInstaller）：只读资源在 sys._MEIPASS 临时目录，可写数据必须放到 exe 同级目录，
# 否则每次双击运行都会用一套全新的临时库，用户数据看起来"丢失"。
FROZEN = getattr(sys, "frozen", False)
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", "")) if FROZEN else Path(__file__).resolve().parent.parent

if FROZEN:
    # exe 所在目录，SQLite / 上传副本 / 导出文件都写这里
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = RESOURCE_DIR

DATA_DIR = RESOURCE_DIR / "data"
STORAGE_DIR = BASE_DIR / "storage"
UPLOAD_DIR = STORAGE_DIR / "uploads"
DB_PATH = STORAGE_DIR / "expense.db"
STATIC_DIR = RESOURCE_DIR / "app" / "static"

# 便于演示：用户给的映射表案例，页面可一键载入 Sheet3
EXAMPLE_MAPPING_FILE = DATA_DIR / "2026创振-思公式费用明细表.xlsx"
EXAMPLE_MAPPING_SHEET = "Sheet3"

# 费用大类顺序（数字越小越靠前），序号 1.1 / 2.1 由此生成
CATEGORIES = ["财务费用", "经营费用", "管理费用", "销售费用"]
CATEGORY_ORDER = {name: i + 1 for i, name in enumerate(CATEGORIES)}
UNKNOWN_CATEGORY_ORDER = 99

SUPPORTED_SUFFIXES = {".xls", ".xlsx"}

# 表头文字识别（按文字匹配，不写死列序号）
TITLE_KEYS = ("结算对帐表", "结算对账单", "结算对账表")
SUBJECT_KEYS = ("明细科目",)
DEBIT_KEYS = ("借方",)
CREDIT_KEYS = ("贷方",)
CURRENT_KEYS = ("本期发生额", "本月发生额")
YEAR_KEYS = ("本年发生额",)
BEGIN_KEYS = ("期初余额",)
END_KEYS = ("期末余额",)
MONTH_KEYS = ("月份",)
TOTAL_KEYS = ("合计", "小计", "总计")
