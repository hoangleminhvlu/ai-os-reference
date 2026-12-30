# -*- coding: utf-8 -*-
"""TL3 bản 0.3 (06/12/2026): kết quả thử ứng dụng Windows, Android 6.12.6 (build từ nhánh main, không có mục Giáo dục):
trang bìa và hộp Lưu ý ở 1.1. Chức năng Bản Giáo dục giữ nhãn ĐANG PHÁT TRIỂN.
Đầu vào: TL3 bản 0.2 ĐÃ điền mục lục. Đầu ra: bản 0.3 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v03.py <TL3_v02.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE, APP = "06/12/2026", "6.12.6"


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.3, bản dự thảo ngày {DATE} (cập nhật bản 0.2: kết quả thử ứng dụng {APP})")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 "AI Platform và AI Workspace nhánh edu-edition ngày 06/12/2026 (iThunder-AI-OS PR #13, ai-workspace PR #27), "
                 "Bản Giáo dục EDITION=edu; chưa triển khai. AI-TECH Center đang chạy Bản Doanh nghiệp nhánh main (có chế độ "
                 f"Tự động), ứng dụng Windows, Android {APP} (đã thử ngày {DATE}, chưa có mục Giáo dục)")

    box = doc.find("Tài liệu mô tả mã nguồn nhánh edu-edition", "tbl")
    doc.replace_in(box,
                   f"ứng dụng Windows, Android {APP} build từ nhánh main nên chưa có mục Giáo dục, khi Tổ chức bật Bản Giáo dục "
                   "hãy dùng bản Web.",
                   f"ứng dụng Windows, Android {APP} build từ nhánh main nên chưa có mục Giáo dục. Đã thử ngày {DATE} trên "
                   "Windows 11 và máy ảo Android 16: ứng dụng cài đặt được, kết nối AI Gateway và chạy được, không có mục Lớp "
                   "Học phần, DevOps Lab, Lưu trữ AI-LMS. Khi Tổ chức bật Bản Giáo dục, hãy dùng bản Web.")

    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = tl3(src, os.path.join(out, T3[:-5] + ".src.docx"))
    print("tl3", len(d.changes), "thay đổi")
    for c in d.changes:
        if c != "-":
            print("  -", c)
