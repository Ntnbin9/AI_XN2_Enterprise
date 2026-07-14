from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_DIR = BASE_DIR / "templates"
OUTPUT_DIR = BASE_DIR / "output"
DATA_DIR = BASE_DIR / "data"
LOG_DIR = BASE_DIR / "logs"

APP_TITLE = "AI XN2 Enterprise 1.0.1"

DOCUMENT_TYPES = {
    "Tờ trình": "ToTrinh.docx",
    "Công văn": "CongVan.docx",
    "Báo cáo": "BaoCao.docx",
    "Biên bản": "BienBan.docx",
    "Thông báo": "ThongBao.docx",
    "Quyết định": "QuyetDinh.docx",
    "Hợp đồng": "HopDong.docx",
    "Phụ lục": "PhuLuc.docx",
}
