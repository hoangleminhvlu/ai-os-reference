# -*- coding: utf-8 -*-
"""TL1 bản 0.43 (22/12/2026): các chức năng cần AI Platform mới đã chạy thật tại Khoa CNTT (VLU-CNTT): AI Platform Bản Giáo dục
94b8b69 và bản Web 6.12.21 triển khai ngày 22/12/2026. Đổi nhãn sang ĐÃ CÓ: thiết bị tin cậy, nhãn bản / chức năng theo AI
Platform, Metadata, OCR. Các Tổ chức khác (Bản Doanh nghiệp) chưa cập nhật AI Platform.
Đầu vào: TL1 bản 0.42 ĐÃ điền mục lục. Đầu ra: <thư mục ra>/<tên>.src.docx, sau đó chạy build_toc.py TL1.
    python update_tl1_v043.py <TL1_v042.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import flip_label, new_section, unfill_toc  # noqa: E402
from update_tl1_v041 import T1, para_with  # noqa: E402

DATE = "22/12/2026"
OK = "[[ĐÃ CÓ]]"


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.43, bản dự thảo ngày {DATE} (cập nhật bản 0.42: thiết bị tin cậy, Metadata, nhận dạng chữ OCR đã chạy tại "
                 "Khoa CNTT, VLU-CNTT)")
    row = t.rows[doc.find_row(t, "Phiên bản phần mềm đối chiếu")]._tr
    for old, new in [
            ("và thiết bị tin cậy (AI Platform nhánh main ngày 14/12/2026) chưa triển khai;",
             "và thiết bị tin cậy (AI Platform nhánh main ngày 14/12/2026) đã chạy tại Khoa CNTT (VLU-CNTT, AI Platform Bản Giáo dục "
             f"nhánh main ngày 21/12/2026, triển khai ngày {DATE}), các Tổ chức khác chưa triển khai;"),
            ("phát hành ngày 15/12/2026, bản Web 6.12.14 chưa triển khai;", "phát hành ngày 15/12/2026;"),
            ("cần AI Platform Bản Giáo dục nhánh main ngày 16/12/2026 (chưa triển khai);",
             "cần AI Platform Bản Giáo dục nhánh main từ ngày 16/12/2026 (đã triển khai tại Khoa CNTT);"),
            ("ở bản Web nhánh main ngày 21/12/2026 (chưa triển khai);",
             f"ở bản Web 6.12.21 (đã triển khai tại Khoa CNTT ngày {DATE}, các Tổ chức khác đang dùng bản Web 6.12.16);"),
            ("cần AI Platform Bản Giáo dục nhánh main ngày 21/12/2026 hoặc AI Platform Bản Doanh nghiệp nhánh main ngày 22/12/2026 "
             "(chưa triển khai);",
             "cần AI Platform Bản Giáo dục nhánh main ngày 21/12/2026 (đã triển khai tại Khoa CNTT) hoặc AI Platform Bản Doanh "
             "nghiệp nhánh main ngày 22/12/2026 (chưa triển khai);")]:
        doc.replace_in(row, old, new)

    # ---- 2.4, 2.5, 9.1
    n = "Từ 6.12.16, khung AI Workspace của Tổ chức có thêm nhãn"
    doc.replace_in(para_with(doc, n), "(cần AI Platform cập nhật; AI Platform 6.12.x không có nhãn)",
                   "(như Khoa CNTT; AI Platform chưa cập nhật không có nhãn)")
    flip_label(doc, n)
    n = "Từ ứng dụng Android 6.12.15, khi AI Platform của Tổ chức đã cập nhật: sau một lần quét FaceID"
    doc.replace_in(para_with(doc, n), "khi AI Platform của Tổ chức đã cập nhật:",
                   f"khi AI Platform của Tổ chức đã cập nhật (Khoa CNTT đã có, kiểm tra ngày {DATE}; các Tổ chức khác chưa cập nhật):")
    flip_label(doc, "Thiết bị tin cậy trên điện thoại  ")
    flip_label(doc, "Điện thoại đang được tin cậy (mục 2.5) có nhãn Tin cậy đến")

    # ---- 5.2, 5.5, 5.8
    t = next(x for x in doc.d.tables if "có nhận dạng chữ (OCR, đang phát triển)" in doc.text_of(x._tbl))
    r = doc.find_row(t, "có nhận dạng chữ (OCR, đang phát triển)")
    doc.replace_in(t.rows[r]._tr, "(OCR, đang phát triển)", f"(OCR; Khoa CNTT có từ ngày {DATE})")
    flip_label(doc, "trang này có thêm khung Metadata cho Kho Dữ liệu")
    n = "Metadata là phần mô tả một tệp: tiêu đề, tác giả"
    doc.replace_in(para_with(doc, n), "; hiện chưa Tổ chức nào cập nhật.",
                   f". Khoa CNTT đã cập nhật (kiểm tra ngày {DATE}); các Tổ chức khác chưa cập nhật.")
    flip_label(doc, n)

    # ---- 11
    t = next(x for x in doc.d.tables if "(đang phát triển ở AI Platform Bản Doanh nghiệp" in doc.text_of(x._tbl))
    r = doc.find_row(t, "(đang phát triển ở AI Platform Bản Doanh nghiệp")
    doc.replace_in(t.rows[r]._tr, "(đang phát triển ở AI Platform Bản Doanh nghiệp và Bản Giáo dục, mục 5.2)",
                   "(mục 5.2): Khoa CNTT đã có, các Tổ chức khác có khi cập nhật AI Platform")

    # ---- Phụ lục C
    flip_label(doc, "Quản trị viên mở trang Kho Tri thức (/knowledge), chọn Kho")
    flip_label(doc, "Số ngày do kỹ sư vận hành đặt bằng biến TRUSTED_DEVICE_DAYS")
    n = "ở địa chỉ công khai /api/org/info của AI Platform để ẩn, hiện từng mục"
    doc.replace_in(para_with(doc, n), "từ nhánh main ngày 16/12/2026, Bản Doanh nghiệp",
                   "từ nhánh main ngày 16/12/2026 (đã chạy tại Khoa CNTT), Bản Doanh nghiệp")
    flip_label(doc, n)
    n = "nhận dạng chữ trong ảnh chụp và trang PDF quét để RAG, chạy On-Premise"
    doc.replace_in(para_with(doc, n), "AI Platform Bản Giáo dục nhánh main ngày 21/12/2026 và Bản Doanh nghiệp",
                   f"AI Platform Bản Giáo dục nhánh main ngày 21/12/2026 (chạy tại Khoa CNTT từ ngày {DATE}, dùng Tesseract) và Bản "
                   "Doanh nghiệp")
    flip_label(doc, n)

    new_section(doc, "Những điểm mới trong bản 0.42", "Những điểm mới trong bản 0.43",
                f"Khoa CNTT (VLU-CNTT) đã cập nhật AI Platform Bản Giáo dục và bản Web 6.12.21 ngày {DATE}. Các chức năng sau đổi "
                f"nhãn sang {OK}: dùng được tại Khoa CNTT; ở các Tổ chức khác, chức năng chỉ hiện sau khi Tổ chức cập nhật AI "
                "Platform. OCR mới thử trên máy chủ với một ảnh mẫu, chưa thử với văn bản quét thật:",
                "So với bản 0.40, AI Workspace 6.12.21",
                "Tải tài liệu lên Kho trên điện thoại: nút kẹp giấy ở khung AI",
                [("Thiết bị tin cậy: điện thoại đã quét FaceID chỉ cần PassCode trong 30 ngày", "2.5, 9.1, Phụ lục C"),
                 ("Metadata của tệp trong Kho Dữ liệu", "5.5, 5.8, Phụ lục C"),
                 ("Nhận dạng chữ (OCR) trong ảnh chụp và PDF quét", "5.2, 11, Phụ lục C"),
                 ("Nhãn Bản Giáo dục ở trang Đăng nhập, hiện chức năng theo AI Platform", "2.4, Phụ lục C")])
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = tl1(src, os.path.join(out, T1[:-5] + ".src.docx"))
    print("tl1", len(d.changes), "thay đổi")
