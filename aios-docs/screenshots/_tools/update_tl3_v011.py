# -*- coding: utf-8 -*-
"""TL3 bản 0.11 (09/12/2026): ứng dụng AI Workspace cho iPhone, iPad, máy Mac đang build thử trên GitHub Actions
(ai-workspace PR #26, hợp nhất 09/12/2026, main afff863), chưa phát hành; sau khi Khoa CNTT đóng bản Web (sau 20/12/2026),
sinh viên, giảng viên chỉ có iPhone, iPad, máy Mac cần dùng máy Windows hoặc Android. Xem TL1 0.33 mục 2.8, TL2 0.31 mục 4.6.
- Trang bìa; hộp Lưu ý 1.1; 1.4.
Đầu vào: TL3 bản 0.10 ĐÃ điền mục lục. Đầu ra: bản 0.11 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v011.py <TL3_v010.docx> <thư mục ra>"""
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
                 f"0.11, bản dự thảo ngày {DATE} (cập nhật bản 0.10: ứng dụng cho iPhone, iPad, máy Mac đang build thử, "
                 "chưa phát hành)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 f"AI Platform và AI Workspace nhánh main ngày {DATE} (iThunder-AI-OS c6a5060, ai-workspace afff863; đã gồm "
                 "Bản Giáo dục: iThunder-AI-OS PR #13, ai-workspace PR #27, #30), Bản Giáo dục EDITION=edu. Tại Khoa Công nghệ "
                 f"Thông tin (VLU-CNTT, {GW}): AI Platform triển khai ngày 07/12/2026 (52eabe7, mã chạy giống nhánh main), bản "
                 f"Web cập nhật ngày {DATE}. AI-TECH Center và các Tổ chức khác chạy Bản Doanh nghiệp; ứng dụng Windows, "
                 f"Android {VER} dùng chung cho mọi Tổ chức; ứng dụng iOS, iPadOS, macOS đang build thử")

    box = doc.find("Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin", "tbl")
    doc.set_note(box,
                 f"Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, {GW}) ngày "
                 "07/12/2026, có dữ liệu đào tạo thật: danh mục từ AI-LMS và Lớp HP, người học của Học kỳ 252 (mục 5.2). Đăng "
                 "ký học phần Học kỳ 252 (mục 2.2) mở từ 17:02 ngày 07/12/2026 đến 23:59 ngày 20/12/2026. Các Tổ chức khác, kể "
                 f"cả AI-TECH Center, chạy Bản Doanh nghiệp. Dùng ứng dụng Windows, Android **{VER}** (trang phát hành "
                 "https://github.com/hoangleminhvlu/ai-workspace/releases/latest): lần đầu mở, nhập địa chỉ AI Gateway của "
                 f"Khoa ({GW}) rồi đăng nhập; mục Lớp Học phần có ngay trong ứng dụng, không có ứng dụng riêng cho Bản Giáo "
                 f"dục. Từ ngày {DATE}, bản Web của các Tổ chức đóng lại; Khoa CNTT vẫn mở bản Web trong thời gian đăng ký học "
                 "phần (tới 20/12/2026), sau đó dùng ứng dụng như các Tổ chức khác. Ứng dụng cho iPhone, iPad, máy Mac đang "
                 "được build thử, chưa phát hành (TL1, mục 2.8): sau khi bản Web đóng, người chỉ có các thiết bị này dùng máy "
                 "Windows hoặc điện thoại Android (ví dụ máy của phòng thực hành), hoặc liên hệ Khoa.")

    p = doc.find("Mục Lớp Học phần có trên ứng dụng Windows, Android từ bản 6.12.8", "p")
    doc.replace_in(p, "trang một Lớp Học phần.",
                   "trang một Lớp Học phần. Ứng dụng cho iPhone, iPad, máy Mac đang build thử, chưa phát hành.")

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
