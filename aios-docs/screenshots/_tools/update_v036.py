# -*- coding: utf-8 -*-
"""TL2 bản 0.36 (22/12/2026): thiết bị tin cậy, Metadata, nhận dạng chữ OCR đã chạy thật ở Bản Giáo dục tại VLU-CNTT
(iThunder-AI-OS-EDU 94b8b69, bản Web 6.12.21 ai-workspace befd337). Bản Doanh nghiệp 7fd05e2 vẫn chưa triển khai.
- Trang bìa; "Những điểm mới trong bản 0.36"; 6.4, 7.6, 7.8, 7.9, 9.4 (hộp mới), 12.1, 12.2, A.2.
Đầu vào: TL2 bản 0.35 ĐÃ điền mục lục. Đầu ra: <thư mục ra>/<tên>.src.docx, sau đó chạy build_toc.py TL2.
    python update_v036.py <TL2_v035.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, flip_label, new_section, unfill_toc  # noqa: E402
from update_v034 import T2, para  # noqa: E402

DATE = "22/12/2026"
EDU = "đã chạy ở Bản Giáo dục"


def row_replace(doc, needle, old, new):
    """Thay trong đúng một hàng bảng chứa needle."""
    trs = [tr for tr in doc.body.iter(qn("w:tr")) if needle in doc.text_of(tr)]
    if len(trs) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(trs)} hàng")
    doc.replace_in(trs[0], old, new)


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.36, bản dự thảo ngày {DATE} (cập nhật bản 0.35: OCR, thiết bị tin cậy, Metadata đã chạy ở Bản Giáo dục tại "
                 "VLU-CNTT)")
    doc.replace_in(t.rows[doc.find_row(t, "Phiên bản phần mềm đối chiếu")]._tr,
                   "mô tả ở mục 6.4, 7.9, chưa triển khai; gói triển khai đã chuẩn bị (mục 9.4)",
                   "mô tả ở mục 6.4, 7.9, chưa triển khai; gói triển khai đã chuẩn bị (mục 9.4). Riêng VLU-CNTT chạy Bản Giáo dục "
                   f"(iThunder-AI-OS-EDU 94b8b69) và bản Web 6.12.21 (ai-workspace befd337) từ ngày {DATE}, đã có cả ba chức năng "
                   "này; các Tổ chức khác dùng bản Web 6.12.16")

    n = "Thiết bị tin cậy (iThunder-AI-OS PR #18, chưa triển khai)"
    doc.replace_in(para(doc, n), "(iThunder-AI-OS PR #18, chưa triển khai)",
                   f"(iThunder-AI-OS PR #18; {EDU} tại VLU-CNTT, Bản Doanh nghiệp chưa triển khai)")
    flip_label(doc, "Sau một lần quét FaceID thành công, điện thoại có khóa đã đăng ký")

    row_replace(doc, "Metadata theo mẫu cho từng tệp Kho Dữ liệu (tác giả", "mục 7.8, chưa triển khai)", f"mục 7.8, {EDU})")
    row_replace(doc, "Có OCR lấy chữ từ ảnh, PDF quét", "(mục 7.9, chưa triển khai)", f"(mục 7.9, {EDU})")

    n = "47 định dạng mặc định). Chỉ tệp PDF"
    doc.replace_in(para(doc, n), "chưa triển khai tại Tổ chức nào, gói triển khai đã chuẩn bị (mục 9.4).",
                   f"{EDU} tại VLU-CNTT; Bản Doanh nghiệp chưa triển khai, gói triển khai đã chuẩn bị (mục 9.4).")
    flip_label(doc, n)
    n = "AI Platform nhận dạng chữ trong ảnh chụp và trang PDF quét từ văn bản giấy để nạp vào Kho Tri thức"
    doc.replace_in(para(doc, n), "chưa triển khai tại Tổ chức nào, gói triển khai đã chuẩn bị (mục 9.4).",
                   f"Bản Giáo dục chạy tại VLU-CNTT từ ngày {DATE}; Bản Doanh nghiệp chưa triển khai, gói triển khai đã chuẩn bị "
                   "(mục 9.4).")
    flip_label(doc, n)
    doc.replace_in(para(doc, "Chất lượng: thử trên máy phát triển với Tesseract 5.5.0"),
                   "một PDF quét sai dấu một chữ. Chưa thử",
                   f"một PDF quét sai dấu một chữ. Ngày {DATE}, trên máy chủ VLU-CNTT, một ảnh mẫu một dòng tiếng Việt đọc đúng trong "
                   "khoảng 0,5 giây. Chưa thử")

    # ---- 9.4
    box = doc.find("Nâng cấp lên bản ngày 22/12/2026 (OCR, thiết bị tin cậy, Metadata; iThunder-AI-OS 7fd05e2", "tbl")
    doc.replace_in(box, "chưa triển khai tại Tổ chức nào)", "chưa triển khai tại Tổ chức Bản Doanh nghiệp nào)")
    doc.note_after(box, "Lưu ý",
                   f"Đã triển khai ngày {DATE} tại VLU-CNTT bằng gói Bản Giáo dục (iThunder-AI-OS-EDU 94b8b69, thay bản d85f7b9), rồi "
                   "gói Web 6.12.21 (thay bản 6.12.16, bản Web đóng). Gói không sửa .env. Sau khi chạy: gói tự kiểm tra đạt; "
                   "/api/org/info trả edition = edu và đủ features, có ocr; máy chủ dùng Tesseract (vie+eng) và có pdftoppm; các API "
                   "cần đăng nhập trả 401; nhật ký không có lỗi. Có bản sao lưu để quay lui cả hai gói. Chưa thử bằng tài khoản người "
                   "dùng thật: đăng nhập, FaceID, RAG từ văn bản quét thật.", blank_template=blank_para(doc))

    # ---- 12.1, 12.2, A.2
    row_replace(doc, "sổ đăng ký kho, lưu trữ và khôi phục, OCR", "OCR (chưa triển khai)", f"OCR ({EDU})")
    row_replace(doc, "đoạn kèm tên tài liệu và mục; OCR (chưa triển khai)", "OCR (chưa triển khai)", f"OCR ({EDU})")
    row_replace(doc, "GET /api/data/metadata/templates?domain=", "(mục 7.8, chưa triển khai)", f"(mục 7.8, {EDU})")

    new_section(doc, "Những điểm mới trong bản 0.35", "Những điểm mới trong bản 0.36",
                f"Ngày {DATE}, VLU-CNTT cập nhật AI Platform Bản Giáo dục 94b8b69 và bản Web 6.12.21. Các chức năng sau đổi nhãn sang "
                "[[ĐÃ CÓ]] vì đã chạy ở Bản Giáo dục; Bản Doanh nghiệp (7fd05e2) chưa triển khai tại Tổ chức nào:",
                "Giao diện AI Workspace 6.12.11 được sắp xếp lại",
                "Metadata từng tệp theo mẫu (Dublin Core, Công văn đến / đi",
                [("Thiết bị tin cậy cho điện thoại", "6.4"),
                 ("Metadata cho Kho Dữ liệu", "7.6, 7.8, A.2"),
                 ("Nhận dạng chữ (OCR) ảnh chụp, PDF quét; kết quả thử trên máy chủ", "7.6, 7.9, 12.1, 12.2"),
                 ("Kết quả triển khai tại VLU-CNTT và những gì chưa thử", "9.4")])
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = tl2(src, os.path.join(out, T2[:-5] + ".src.docx"))
    print("tl2", len(d.changes), "thay đổi")
