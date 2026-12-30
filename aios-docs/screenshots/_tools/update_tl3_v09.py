# -*- coding: utf-8 -*-
"""TL3 bản 0.9 (08/12/2026): Bản Giáo dục đã hợp nhất vào nhánh chính (iThunder-AI-OS #13, ai-workspace #27, #30); một
ứng dụng AI Workspace cho mọi Tổ chức, ứng dụng Windows, Android 6.12.8 có mục Lớp Học phần khi Tổ chức bật Bản Giáo dục.
- Trang bìa (Phiên bản, Phiên bản phần mềm đối chiếu); hai hộp Lưu ý (đầu tài liệu, 1.1); 1.4 (ứng dụng, ẩn / hiện, tải lại
  trang trên bản Web cũ); 5.1 (một mã nguồn, chỉ khác EDITION).
Đầu vào: TL3 bản 0.8 ĐÃ điền mục lục. Đầu ra: bản 0.9 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v09.py <TL3_v08.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
import copy  # noqa: E402
from doc_versioning import blank_para, unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE, VER = "08/12/2026", "6.12.8"


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.9, bản dự thảo ngày {DATE} (cập nhật bản 0.8: Bản Giáo dục đã hợp nhất vào nhánh chính, ứng dụng "
                 f"Windows, Android {VER} có mục Lớp Học phần)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 f"AI Platform và AI Workspace nhánh main ngày {DATE} (đã hợp nhất Bản Giáo dục: iThunder-AI-OS PR #13, "
                 "ai-workspace PR #27, #30), Bản Giáo dục EDITION=edu. Đã triển khai dùng thử tại AI Gateway của Khoa Công "
                 "nghệ Thông tin (VLU-CNTT, https://ai-tech.vlu.edu.vn) ngày 07/12/2026 từ nhánh edu-edition, cùng chức năng. "
                 "AI-TECH Center chạy Bản Doanh nghiệp; ứng dụng Windows, Android "
                 f"{VER} dùng chung cho mọi Tổ chức, hiện mục Lớp Học phần khi Tổ chức bật Bản Giáo dục")

    box = doc.find("Nhánh edu-edition chưa hợp nhất vào nhánh chính", "tbl")
    doc.set_note(box,
                 "Từ ngày 07/12/2026, Bản Giáo dục chạy dùng thử tại AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, "
                 "https://ai-tech.vlu.edu.vn) để người dùng đánh giá, nên các chức năng ở chương 1 đến 4 mang nhãn [[ĐÃ CÓ]]. "
                 f"Ngày {DATE}, mã Bản Giáo dục đã hợp nhất vào nhánh chính: một mã nguồn và một ứng dụng AI Workspace cho mọi "
                 "Tổ chức, chỉ khác biến EDITION (mục 5.1); góp ý trong thời gian đánh giá vẫn có thể làm thay đổi giao diện. "
                 "DevOps Lab (mục 2.7, 3.7, 5.3) và chuyển đổi tệp, lịch sử từ AI-LMS (mục 5.4 đến 5.7) giữ nhãn "
                 "[[ĐANG PHÁT TRIỂN]]: đã kiểm thử tự động và thử với dữ liệu mẫu, chưa chạy trên máy chủ Lab và máy chủ tệp "
                 "AI-LMS thật.")

    box = doc.find("build từ nhánh main nên chưa có mục Lớp Học phần", "tbl")
    doc.set_note(box,
                 "Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, "
                 "https://ai-tech.vlu.edu.vn) ngày 07/12/2026 (AI Platform và bản Web nhánh edu-edition, đã gồm mọi chức năng "
                 "của nhánh chính như chế độ Tự động), có dữ liệu đào tạo thật: danh mục từ AI-LMS và Lớp HP, người học của "
                 "Học kỳ 252 (mục 5.2). Đăng ký học phần Học kỳ 252 (mục 2.2) mở từ 17:02 ngày 07/12/2026 đến 23:59 ngày "
                 "20/12/2026. Các Tổ chức khác, kể cả AI-TECH Center, vẫn chạy Bản Doanh nghiệp. Từ ứng dụng Windows, Android "
                 f"**{VER}** (trang phát hành https://github.com/hoangleminhvlu/ai-workspace/releases/latest), mục Lớp Học "
                 "phần có ngay trong ứng dụng khi chọn Tổ chức Khoa CNTT, không có ứng dụng riêng cho Bản Giáo dục; đã thử với "
                 "AI Gateway giả lập, chưa thử với AI Gateway của Khoa. Ứng dụng 6.12.6 trở về trước chưa có mục này: cài bản "
                 "mới hoặc dùng bản Web.")

    p = doc.find("Trên AI Workspace, bấm Lớp Học phần ở thanh bên trái.", "p")
    tbl = p.getnext()
    gap = copy.deepcopy(blank_para(doc))   # dòng trống sau bảng như các bảng khác
    tbl.addnext(gap)
    doc.para_after(gap, p,
                   f"Mục Lớp Học phần có trên bản Web và ứng dụng Windows, Android từ bản {VER}, chỉ hiện khi AI Gateway của Tổ "
                   "chức bật Bản Giáo dục; Tổ chức khác không thấy mục này, mở thẳng địa chỉ /edu cũng quay về trang chủ. "
                   "Trên bản Web triển khai ngày 07/12/2026, tải lại (F5) trang một Lớp Học phần có thể ra trang trắng: bấm "
                   f"Lớp Học phần từ trang chủ để mở lại (đã sửa trong ứng dụng {VER} và nhánh chính).")
    doc.changes.append("1.4: ứng dụng, ẩn / hiện, tải lại trang")

    p = doc.find("Tại VLU-CNTT, Bản Giáo dục được bật ngày 07/12/2026 bằng gói triển khai", "p")
    doc.para_after(p, p,
                   f"Từ ngày {DATE}, Bản Giáo dục nằm trong nhánh main của iThunder-AI-OS và ai-workspace: Tổ chức giáo dục "
                   "và doanh nghiệp triển khai cùng một mã nguồn, Bản Giáo dục chỉ cần EDITION=edu. Với EDITION khác edu, AI "
                   "Platform không gắn các API /api/edu/* (trừ /api/edu/info trả enabled=false) và AI Workspace ẩn mọi mục "
                   "Giáo dục; mã giao diện Giáo dục chỉ được tải khi mở trang Lớp Học phần. Bộ kiểm thử tự động của AI "
                   "Platform đạt với cả EDITION=enterprise và EDITION=edu.")
    doc.changes.append("5.1: một mã nguồn, chỉ khác EDITION")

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
