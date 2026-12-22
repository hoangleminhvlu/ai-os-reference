# -*- coding: utf-8 -*-
"""TL1 0.46, TL2 0.39 (22/12/2026): hệ thống còn lại của IS-TECH đã cài Tesseract, OCR bật ở cả 9 Tổ chức. TL3 không đổi.
Đầu vào: thư mục chứa hai tệp .docx bản trước (ĐÃ điền mục lục). Đầu ra: <thư mục ra>/<tên>.src.docx, sau đó chạy build_toc.py.
    python update_ocr_istech_20261222.py <thư mục bản trước> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from doc_versioning import new_section  # noqa: E402
from update_aitech_20261222 import DATE, T1, T2, fix, start  # noqa: E402

WHAT = "OCR đã bật ở cả 9 Tổ chức, gồm mọi hệ thống của IS-TECH"


def tl1(src, dst):
    doc = start(src, "0.46", "0.45", WHAT)
    fix(doc, "nhận dạng chữ trong ảnh chụp và trang PDF quét để RAG, chạy On-Premise",
        ("dùng Tesseract; một hệ thống của IS-TECH chưa cài)", "dùng Tesseract)"))
    new_section(doc, "Những điểm mới trong bản 0.45", "Những điểm mới trong bản 0.46",
                f"Ngày {DATE}, hệ thống còn lại của IS-TECH đã bật nhận dạng chữ (OCR), nên OCR dùng được ở cả 9 Tổ chức. Khi thử với ảnh "
                "mẫu, có một chữ bị đọc sai dấu: với văn bản quan trọng, hãy đối chiếu với bản gốc:",
                "So với bản 0.40, AI Workspace 6.12.21",
                "Tải tài liệu lên Kho trên điện thoại: nút kẹp giấy ở khung AI",
                [("Nhận dạng chữ (OCR) tại mọi hệ thống của IS-TECH", "5.2, Phụ lục C")])
    doc.save(dst)
    return doc


def tl2(src, dst):
    doc = start(src, "0.39", "0.38", WHAT)
    fix(doc, "Chất lượng: thử trên máy phát triển với Tesseract 5.5.0",
        ("đọc đúng trong khoảng 0,2 đến 1,7 giây.",
         "đọc đúng trong khoảng 0,2 đến 1,7 giây; ở hệ thống IS-TECH cài sau cùng, trang PDF quét mẫu đọc đúng, ảnh mẫu sai dấu một chữ "
         "(\"đào tạo\" thành \"dao tạo\")."))
    fix(doc, "Kết quả ngày 22/12/2026 tại cả 9 Tổ chức",
        ("Tesseract (vie+eng); một hệ thống của IS-TECH chưa cài Tesseract nên OCR còn tắt.", "Tesseract (vie+eng), OCR đã bật."))
    new_section(doc, "Những điểm mới trong bản 0.38", "Những điểm mới trong bản 0.39",
                f"Ngày {DATE}, hệ thống còn lại của IS-TECH đã cài Tesseract, OCR bật ở cả 9 Tổ chức:",
                "Giao diện AI Workspace 6.12.11 được sắp xếp lại",
                "Metadata từng tệp theo mẫu (Dublin Core, Công văn đến / đi",
                [("OCR tại mọi hệ thống của IS-TECH, kết quả thử", "7.9, 9.4")])
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    for f, name in ((tl1, T1), (tl2, T2)):
        d = f(os.path.join(src, name), os.path.join(out, name[:-5] + ".src.docx"))
        print(f.__name__, len(d.changes), "thay đổi")
