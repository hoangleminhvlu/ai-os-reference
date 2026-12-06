# -*- coding: utf-8 -*-
"""TL3 bản 0.2 (06/12/2026): quan hệ của Bản Giáo dục với chế độ Tự động (AI Gateway tự chọn mô hình, đã triển khai tại
AI-TECH Center ngày 06/12/2026 trên Bản Doanh nghiệp) và ứng dụng Windows, Android 6.12.6 (build từ nhánh main, chưa có mục
Giáo dục). Chức năng Bản Giáo dục giữ nhãn ĐANG PHÁT TRIỂN.
- Trang bìa; hộp Lưu ý ở 1.1; 3.3 chấm AI dùng mô hình cố định; 3.4 tự luận; bảng biến EDU_GRADER_MODEL ở 5.1.
Đầu vào: TL3 bản 0.1 ĐÃ điền mục lục. Đầu ra: bản 0.2 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v02.py <TL3_v01.docx> <thư mục ra>"""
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
                 f"0.2, bản dự thảo ngày {DATE} (cập nhật bản 0.1: chấm AI và chế độ Tự động, ứng dụng {APP})")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 "AI Platform và AI Workspace nhánh edu-edition ngày 06/12/2026 (iThunder-AI-OS PR #13, ai-workspace PR #27), "
                 "Bản Giáo dục EDITION=edu; chưa triển khai. AI-TECH Center đang chạy Bản Doanh nghiệp nhánh main (có chế độ "
                 f"Tự động), ứng dụng Windows, Android {APP}")

    box = doc.find("Tài liệu mô tả mã nguồn nhánh edu-edition", "tbl")
    doc.set_note(box, "Tài liệu mô tả mã nguồn nhánh edu-edition ngày 06/12/2026 (iThunder-AI-OS PR #13, ai-workspace PR #27), "
                      "CHƯA triển khai cho người dùng. AI-TECH Center đang chạy Bản Doanh nghiệp; ứng dụng Windows, Android "
                      f"{APP} build từ nhánh main nên chưa có mục Giáo dục, khi Tổ chức bật Bản Giáo dục hãy dùng bản Web. Ảnh "
                      "màn hình dùng dữ liệu mẫu: tên người, mã sinh viên, máy chủ Lab đều là giả lập.")

    # ---- 3.3 chấm AI: mô hình cố định
    p = doc.find("Chấm AI bài chưa chấm", "p")
    doc.para_after(p, p, "Chấm AI luôn dùng một mô hình cố định: mô hình chọn cho bài tập (hoặc ca thi), nếu không chọn thì "
                         "mô hình **EDU_GRADER_MODEL** của Tổ chức, sau cùng là mô hình mặc định của Máy chủ AI. Chế độ Tự "
                         "động của AI Gateway (TL1 mục 4.3) không áp dụng cho chấm điểm, để mọi bài của cùng một bài tập được "
                         "chấm bằng cùng một mô hình và cùng rubric.")

    # ---- 3.4 tự luận
    p = doc.find("luận chấm AI hoặc chấm tay)", "p")
    doc.replace_in(p, "luận chấm AI hoặc chấm tay)", "luận chấm AI bằng mô hình cố định như mục 3.3, hoặc chấm tay)")

    # ---- 5.1 bảng biến
    t = doc.table("EDU_GRADER_MODEL")
    doc.set_cell(t, doc.find_row(t, "EDU_GRADER_MODEL"), 1,
                 "Mô hình chấm AI mặc định (bài tập, tự luận); chấm AI không dùng chế độ Tự động", code=False)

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
