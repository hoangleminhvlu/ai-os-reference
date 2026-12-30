# -*- coding: utf-8 -*-
"""TL3 bản 0.15 (14/12/2026): Lớp Học phần trên điện thoại (giao diện gọn, AI Workspace 6.12.14 và iThunder AI Workspace EDU
6.12.14: ai-workspace PR #43, main 9ece793; ai-workspace-edu PR #4, main 81e59b9, tag v6.12.14; Release v6.12.14 ở
ai-workspace và ai-workspace-edu-releases). Bản Web 6.12.14 (gói Web EDU 81e59b9) chưa triển khai tại VLU-CNTT.
- Trang bìa; hộp Lưu ý chương 1; 1.4 (đoạn ứng dụng, phần mới Trên điện thoại, ảnh màn hình mới); 2.7; 6.1.
Ảnh: tl3_15_compact_edu.png (ba khung điện thoại 390x844 của sinh viên: Lớp của tôi, Thời khóa biểu, Đăng ký học phần), chụp
từ ai-workspace-edu main 81e59b9 với AI Gateway giả lập mock_edu.py.
Đầu vào: TL3 bản 0.14 ĐÃ điền mục lục. Đầu ra: bản 0.15 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v015.py <TL3_v014.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import insert_picture, renumber_shots, unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE = "14/12/2026"
SHOT = lambda n: os.path.join(HERE, "..", n)  # noqa: E731
LBL = "[[ĐANG PHÁT TRIỂN]]"
CAP = "Ảnh màn hình 1. "


def para_with(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def shot_width(doc, caption_needle):
    pic = doc.find(caption_needle, "p").getprevious()
    return int(next(pic.iter(qn("wp:extent"))).get("cx")) / 360000


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.15, bản dự thảo ngày {DATE} (cập nhật bản 0.14: Lớp Học phần trên điện thoại, giao diện gọn)")
    r = doc.find_row(t, "Phiên bản phần mềm đối chiếu")
    doc.replace_in(t.rows[r]._tr, "phát hành ngày 13/12/2026 (AI Workspace 34a7d82, tag v6.12.13);",
                   f"phát hành ngày 13/12/2026 (AI Workspace 34a7d82, tag v6.12.13); ứng dụng 6.12.14 và iThunder AI Workspace "
                   f"EDU 6.12.14 (giao diện gọn cho điện thoại, AI Workspace EDU 81e59b9) phát hành ngày {DATE}, bản Web 6.12.14 "
                   "chưa triển khai;")

    box = doc.find("Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin", "tbl")
    doc.replace_in(box, "đã phát hành bản đầu tiên 6.12.13 cho Windows, Android, Linux ngày 13/12/2026",
                   f"đã phát hành bản đầu tiên 6.12.13 cho Windows, Android, Linux ngày 13/12/2026 (bản mới nhất 6.12.14 ngày "
                   f"{DATE}, có giao diện gọn cho điện thoại, mục 1.4)")

    # ---- 1.4
    p = para_with(doc, "Mục Lớp Học phần có trên ứng dụng Windows, Android từ bản 6.12.8")
    doc.replace_in(p, "Ứng dụng iThunder AI Workspace EDU 6.12.13 (Windows, Android, Linux, phát hành ngày 13/12/2026) cũng có "
                      "mục này.",
                   "Ứng dụng iThunder AI Workspace EDU (Windows, Android, Linux; bản đầu tiên 6.12.13 ngày 13/12/2026, bản "
                   f"mới nhất 6.12.14 ngày {DATE}) cũng có mục này.")
    bullet = para_with(doc, "Khi nào thấy: Tổ chức đã cập nhật AI Platform Bản Giáo dục và bật chức năng")
    x = doc.para_after(p, p,
                       f"**Trên điện thoại** {LBL}. Từ 6.12.14 (ứng dụng 6.12.14, iThunder AI Workspace EDU 6.12.14 và bản "
                       "Web khi Tổ chức cập nhật), điện thoại dùng giao diện gọn (TL1, mục 3.4): thay cho thanh bên trái, chạm "
                       "tab **Lớp học** ở thanh dưới cùng để mở Lớp Học phần. Máy tính, máy tính bảng giữ giao diện như trên.")
    for m in ["Sinh viên dùng đủ các thẻ của mình trên điện thoại: Lớp của tôi, Thời khóa biểu, Đăng ký học phần, Tốt nghiệp, "
              "Thực tập; trang lớp (Bài tập, thi, điểm), Nhóm trao đổi, Kho Dữ liệu (chỉ xem) của lớp mở như trên máy tính.",
              "Các thẻ **DevOps Lab**, **Quản lý lớp**, **Lưu trữ AI-LMS**, **Quản trị đào tạo** không hiện trên điện thoại: "
              "dùng máy tính hoặc máy tính bảng. Quyền không đổi: chỉ cách hiển thị gọn lại.",
              "Trang Trợ lý AI lập trình (chương 6) cũng chỉ dùng trên máy tính, máy tính bảng."]:
        x = doc.para_after(x, bullet, m)
    insert_picture(doc, x, SHOT("tl3_15_compact_edu.png"),
                   "Lớp Học phần trên điện thoại (sinh viên): Lớp của tôi, Thời khóa biểu, Đăng ký học phần (dữ liệu mẫu)",
                   shot_width(doc, CAP) * 0.85, CAP)

    # ---- 2.7
    h = doc.heading("2.7. DevOps Lab")
    p = h.getnext()
    while doc.text_of(p).strip() == "":
        p = p.getnext()
    doc.para_after(p, p, "Trên điện thoại (giao diện gọn, mục 1.4) không có thẻ DevOps Lab: mở trên máy tính hoặc máy tính bảng.")

    # ---- 6.1
    p = para_with(doc, "Khi nào thấy: Tổ chức đã cập nhật AI Platform Bản Giáo dục và bật chức năng")
    doc.replace_in(p, "Ứng dụng 6.12.x không có trang này.",
                   "Ứng dụng 6.12.x không có trang này; trên điện thoại (giao diện gọn) trang chỉ nhắc dùng máy tính hoặc "
                   "máy tính bảng.")

    renumber_shots(doc)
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
