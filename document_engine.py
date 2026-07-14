from __future__ import annotations

from datetime import datetime
from pathlib import Path
import os
import re

from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

from settings import TEMPLATE_DIR, OUTPUT_DIR, DOCUMENT_TYPES


def ensure_dirs() -> None:
    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def safe_name(text: str) -> str:
    text = re.sub(r"[^\w\s-]", "", text, flags=re.UNICODE).strip()
    text = re.sub(r"\s+", "_", text)
    return text[:60] or "VanBan"


def auto_content(doc_type: str, subject: str, raw: str) -> str:
    subject = subject.strip() or "nội dung công việc"
    raw = raw.strip()
    if doc_type == "Tờ trình":
        return (
            "Căn cứ chức năng, nhiệm vụ của Xí nghiệp Quản lý nhà sau đầu tư số 2;\n"
            "Căn cứ tình hình thực tế trong quá trình quản lý, vận hành và khai thác các khu vực thuộc phạm vi quản lý của Xí nghiệp;\n\n"
            f"Qua kiểm tra, rà soát thực tế, Xí nghiệp nhận thấy nội dung {subject.lower()} là cần thiết nhằm bảo đảm công tác quản lý, vận hành được duy trì ổn định, đáp ứng yêu cầu phục vụ cư dân, khách hàng và nâng cao hiệu quả khai thác tài sản.\n\n"
            + (raw + "\n\n" if raw else "")
            + "Xí nghiệp Quản lý nhà sau đầu tư số 2 kính đề nghị Ban Lãnh đạo Công ty xem xét, chấp thuận chủ trương để Xí nghiệp có cơ sở triển khai thực hiện theo quy định."
        )
    if doc_type == "Công văn":
        return (
            f"Xí nghiệp Quản lý nhà sau đầu tư số 2 trao đổi về nội dung {subject.lower()} như sau:\n\n"
            + (raw + "\n\n" if raw else "")
            + "Đề nghị Quý đơn vị quan tâm phối hợp thực hiện để bảo đảm tiến độ, hiệu quả công việc và phù hợp với tình hình thực tế quản lý vận hành."
        )
    if doc_type == "Báo cáo":
        return (
            f"Xí nghiệp Quản lý nhà sau đầu tư số 2 báo cáo nội dung {subject.lower()} như sau:\n\n"
            "1. Tình hình thực hiện\n"
            + (raw + "\n\n" if raw else "Các nội dung công việc được triển khai theo chức năng, nhiệm vụ được giao.\n\n")
            + "2. Đánh giá\nCông tác triển khai cơ bản bảo đảm yêu cầu, tuy nhiên cần tiếp tục theo dõi, rà soát và xử lý kịp thời các phát sinh.\n\n"
            "3. Kiến nghị, đề xuất\nKính đề nghị Ban Lãnh đạo Công ty quan tâm chỉ đạo, tạo điều kiện để Xí nghiệp tiếp tục thực hiện nhiệm vụ trong thời gian tới."
        )
    return raw or f"Nội dung liên quan đến: {subject}."


def create_test_templates() -> None:
    ensure_dirs()
    for doc_type, filename in DOCUMENT_TYPES.items():
        path = TEMPLATE_DIR / filename
        if path.exists():
            continue
        doc = Document()
        style = doc.styles["Normal"]
        style.font.name = "Times New Roman"
        style.font.size = Pt(13)

        p = doc.add_paragraph("CÔNG TY TNHH MTV KINH DOANH DỊCH VỤ NHÀ HÀ NỘI")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.runs[0].bold = True
        p = doc.add_paragraph("XÍ NGHIỆP QUẢN LÝ NHÀ SAU ĐẦU TƯ SỐ 2")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.runs[0].bold = True
        doc.add_paragraph("")
        title = doc.add_paragraph(doc_type.upper())
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title.runs[0].bold = True
        title.runs[0].font.size = Pt(16)
        sub = doc.add_paragraph("V/v: {{VU_VIEC}}")
        sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        sub.runs[0].italic = True
        doc.add_paragraph("")
        kg = doc.add_paragraph("Kính gửi: {{KINH_GUI}}")
        kg.runs[0].bold = True
        doc.add_paragraph("")
        doc.add_paragraph("{{NOI_DUNG}}")
        doc.add_paragraph("")
        doc.add_paragraph("Trân trọng!")
        doc.add_paragraph("")
        sign = doc.add_paragraph("XÍ NGHIỆP QLN SAU ĐẦU TƯ SỐ 2\nGIÁM ĐỐC\n\n\n\nNguyễn Thế Nam")
        sign.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        doc.save(path)


def replace_in_paragraphs(doc: Document, mapping: dict[str, str]) -> None:
    for p in doc.paragraphs:
        full = p.text
        new = full
        for key, val in mapping.items():
            new = new.replace(key, val)
        if new != full:
            # simple stable replacement, preserves paragraph level formatting reasonably
            for r in p.runs:
                r.text = ""
            if p.runs:
                p.runs[0].text = new
            else:
                p.add_run(new)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                replace_in_paragraphs(cell, mapping)  # cell has paragraphs/tables interface enough


def create_document(doc_type: str, kinh_gui: str, vu_viec: str, noi_dung: str, use_ai: bool = True) -> Path:
    ensure_dirs()
    create_test_templates()
    filename = DOCUMENT_TYPES.get(doc_type, "ToTrinh.docx")
    template = TEMPLATE_DIR / filename
    if not template.exists():
        raise FileNotFoundError(f"Chưa có mẫu Word: {template}")
    final_content = auto_content(doc_type, vu_viec, noi_dung) if use_ai else noi_dung
    doc = Document(template)
    replace_in_paragraphs(doc, {
        "{{KINH_GUI}}": kinh_gui.strip(),
        "{{VU_VIEC}}": vu_viec.strip(),
        "{{NOI_DUNG}}": final_content.strip(),
    })
    now = datetime.now()
    folder = OUTPUT_DIR / now.strftime("%Y") / now.strftime("%m") / now.strftime("%d")
    folder.mkdir(parents=True, exist_ok=True)
    out = folder / f"{safe_name(doc_type)}_{now.strftime('%Y%m%d_%H%M%S')}.docx"
    doc.save(out)
    os.startfile(out)
    return out
