# -*- coding: utf-8 -*-
"""TL3 bản 0.12 (09/12/2026): ứng dụng AI Workspace cho máy tính Linux bản thử nghiệm 6.12.9 (ai-workspace PR #36, hợp nhất
09/12/2026, main 7e112c6); sau khi Khoa CNTT đóng bản Web (sau 20/12/2026), sinh viên, giảng viên dùng máy Linux (kể cả máy
phòng thực hành) cài được ứng dụng. Xem TL1 0.34 mục 2.8, TL2 0.32 mục 4.6.
- Trang bìa; hộp Lưu ý 1.1; 1.4.
Đầu vào: TL3 bản 0.11 ĐÃ điền mục lục. Đầu ra: bản 0.12 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v012.py <TL3_v011.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE, VER = "09/12/2026", "6.12.9"
GW = "https://ai-tech.vlu.edu.vn"


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.12, bản dự thảo ngày {DATE} (cập nhật bản 0.11: ứng dụng cho máy tính Linux, bản thử nghiệm)")
    r = doc.find_row(t, "Phiên bản phần mềm đối chiếu")
    doc.replace_in(t.rows[r]._tr, "ai-workspace afff863", "ai-workspace 7e112c6")
    doc.replace_in(t.rows[r]._tr, f"Android {VER} dùng chung cho mọi Tổ chức;",
                   f"Android {VER} dùng chung cho mọi Tổ chức; ứng dụng Linux {VER} bản thử nghiệm;")

    box = doc.find("Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin", "tbl")
    doc.replace_in(box, "sau khi bản Web đóng, người chỉ có các thiết bị này dùng máy "
                        "Windows hoặc điện thoại Android (ví dụ máy của phòng thực hành), hoặc liên hệ Khoa.",
                   "sau khi bản Web đóng, người chỉ có các thiết bị này dùng máy Windows, máy Linux (ứng dụng Linux bản thử "
                   "nghiệm, TL1 mục 2.8) hoặc điện thoại Android (ví dụ máy của phòng thực hành), hoặc liên hệ Khoa.")

    p = doc.find("Mục Lớp Học phần có trên ứng dụng Windows, Android từ bản 6.12.8", "p")
    doc.replace_in(p, "Ứng dụng cho iPhone, iPad, máy Mac đang build thử, chưa phát hành.",
                   f"Ứng dụng Linux {VER} (bản thử nghiệm) cũng có mục này. Ứng dụng cho iPhone, iPad, máy Mac đang build thử, "
                   "chưa phát hành.")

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
