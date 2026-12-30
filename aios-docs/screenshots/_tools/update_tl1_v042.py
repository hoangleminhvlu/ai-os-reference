# -*- coding: utf-8 -*-
"""TL1 bản 0.42 (22/12/2026): nhận dạng chữ OCR có ở cả AI Platform Bản Doanh nghiệp (iThunder-AI-OS PR #19, main 7fd05e2,
chưa triển khai), không còn chỉ ở Bản Giáo dục. AI Platform Bản Doanh nghiệp cũng trả edition + features ở /api/org/info.
- Bảng phiên bản, Những điểm mới, 5.2 (cảnh báo), 11 (Định hướng), Phụ lục C. Không đổi ảnh.
- Dẫn chiếu phần OCR sửa từ mục 5.3 thành 5.2.
Đầu vào: TL1 bản 0.41 ĐÃ điền mục lục. Đầu ra: bản 0.42 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chạy
build_toc.py TL1 (đọc _tools/toc_work/<tên>.src.docx).
    python update_tl1_v042.py <TL1_v041.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import new_section, unfill_toc  # noqa: E402
from update_tl1_v041 import DEV, T1, cell_replace, para_with  # noqa: E402

DATE = "22/12/2026"


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.42, bản dự thảo ngày {DATE} (cập nhật bản 0.41: nhận dạng chữ OCR có ở cả AI Platform Bản Doanh nghiệp)")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1,
                 "nhận dạng chữ OCR cần AI Platform Bản Giáo dục nhánh main ngày 21/12/2026 (chưa triển khai);",
                 "nhận dạng chữ OCR cần AI Platform Bản Giáo dục nhánh main ngày 21/12/2026 hoặc AI Platform Bản Doanh nghiệp "
                 f"nhánh main ngày {DATE} (chưa triển khai);")

    # ---- 5.2: cảnh báo PDF quét
    p = para_with(doc, "PDF được quét từ giấy có thể không đọc được.")
    doc.replace_in(p, "AI Platform 6.12.x chỉ đọc phần chữ có sẵn trong tệp. AI Platform Bản Giáo dục từ nhánh main ngày "
                      "21/12/2026 (khi Tổ chức đã cập nhật và cài chương trình nhận dạng chữ)",
                   "AI Platform chưa cập nhật chỉ đọc phần chữ có sẵn trong tệp. AI Platform bản mới (Bản Giáo dục từ ngày "
                   f"21/12/2026, Bản Doanh nghiệp từ ngày {DATE}; khi Tổ chức đã cập nhật và cài chương trình nhận dạng chữ)")

    # ---- 11: Định hướng
    t = doc.table("Nhận dạng chữ (OCR)")
    r = doc.find_row(t, "Nhận dạng chữ (OCR)")
    doc.replace_in(t.rows[r]._tr, "(đang phát triển: AI Platform Bản Giáo dục, mục 5.3)",
                   "(đang phát triển ở AI Platform Bản Doanh nghiệp và Bản Giáo dục, mục 5.2)")

    # ---- phần OCR nằm ở mục 5.2 (bản 0.41 dẫn chiếu nhầm 5.3)
    for needle, old, new in [
            ("Khi AI Platform của Tổ chức có nhận dạng chữ (OCR", "(OCR, đang phát triển, mục 5.3)", "(OCR, đang phát triển)"),
            ("và PDF có phải bản quét không", "có OCR, mục 5.3)", "có OCR, mục 5.2)"),
            ("ảnh chụp và PDF quét khi AI Platform có OCR (mục 5.3).", "có OCR (mục 5.3)", "có OCR (mục 5.2)"),
            ("5.2, 5.3, 11, 12, 13, Phụ lục C", "5.2, 5.3, 11", "5.2, 11")]:
        doc.replace_in(para_with(doc, needle), old, new)

    # ---- Phụ lục C
    p = para_with(doc, "Chức năng theo AI Platform ")
    doc.replace_in(p, "nhánh main ngày 16/12/2026 (chưa triển khai); AI Platform 6.12.x không trả, ứng dụng tự dò từng chức năng.",
                   f"nhánh main ngày 16/12/2026, Bản Doanh nghiệp từ nhánh main ngày {DATE} (chưa triển khai); AI Platform cũ "
                   "hơn không trả, ứng dụng tự dò từng chức năng.")
    p = para_with(doc, "nhận dạng chữ trong ảnh chụp và trang PDF quét để RAG, chạy On-Premise")
    doc.replace_in(p, "AI Platform Bản Giáo dục nhánh main ngày 21/12/2026 (chưa triển khai)",
                   f"AI Platform Bản Giáo dục nhánh main ngày 21/12/2026 và Bản Doanh nghiệp nhánh main ngày {DATE} (chưa "
                   "triển khai)")
    doc.replace_in(p, "bằng biến OCR_ENGINE (mặc định auto).",
                   "bằng biến OCR_ENGINE (mặc định auto; off là tắt), rồi khởi động lại AI Platform. Khi OCR bật, Kho Đám mây "
                   "đã liên kết cũng nạp cả tệp ảnh.")

    new_section(doc, "Những điểm mới trong bản 0.41", "Những điểm mới trong bản 0.42",
                f"So với bản 0.41, AI Platform Bản Doanh nghiệp (nhánh main ngày {DATE}, chưa triển khai) có thêm chức năng "
                f"sau, trước đó chỉ có ở Bản Giáo dục {DEV}:",
                "So với bản 0.40, AI Workspace 6.12.21",
                "Tải tài liệu lên Kho trên điện thoại: nút kẹp giấy ở khung AI",
                [("Nhận dạng chữ (OCR) trong ảnh chụp và PDF quét từ giấy để AI trả lời được từ tài liệu đó",
                  "5.2, 11, Phụ lục C")])
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = tl1(src, os.path.join(out, T1[:-5] + ".src.docx"))
    print("tl1", len(d.changes), "thay đổi")
    for c in d.changes:
        if c != "-":
            print("  -", c)
