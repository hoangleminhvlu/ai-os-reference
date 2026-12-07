# -*- coding: utf-8 -*-
"""TL3 bản 0.5 (07/12/2026): đã nhập dữ liệu đào tạo vào Bản Giáo dục dùng thử tại VLU-CNTT: danh mục AI-LMS (23 học kỳ)
và Lớp HP, người học của Học kỳ 252. Sửa ô Phiên bản, hộp Lưu ý 1.1, thêm đoạn kết quả nhập ở 5.2.
Đầu vào: TL3 bản 0.4 ĐÃ điền mục lục. Đầu ra: bản 0.5 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v05.py <TL3_v04.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE, APP = "07/12/2026", "6.12.6"
SITE = "AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, https://ai-tech.vlu.edu.vn)"


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.5, bản dự thảo ngày {DATE} (cập nhật bản 0.4: đã nhập dữ liệu Học kỳ 252 tại VLU-CNTT)")

    doc.set_note(doc.find("Bản Giáo dục đã triển khai dùng thử tại", "tbl"),
                 f"Bản Giáo dục đã triển khai dùng thử tại {SITE} ngày {DATE} (AI Platform và bản Web nhánh edu-edition, "
                 "đã gồm mọi chức năng của nhánh chính như chế độ Tự động), có dữ liệu đào tạo thật: danh mục từ AI-LMS và "
                 "Lớp HP, người học của Học kỳ 252 (mục 5.2). Các Tổ chức khác, kể cả AI-TECH Center, vẫn chạy Bản Doanh "
                 f"nghiệp. Ứng dụng Windows, Android {APP} build từ nhánh main nên chưa có mục Lớp Học phần, DevOps Lab, "
                 "Lưu trữ AI-LMS; trong thời gian đánh giá, hãy dùng bản Web.",
                 note="Hộp Lưu ý 1.1: có dữ liệu HK252")

    code = doc.find("import_catalog.py --lms-dir", "tbl")
    tpl = doc.find("Mọi script trong scripts/edu/ mặc định chạy thử", "p")
    doc.para_after(code, tpl,
                   f"Kết quả nhập tại VLU-CNTT ngày {DATE}, mỗi bước chạy thử rồi mới ghi: danh mục AI-LMS gồm 23 học kỳ, "
                   "375 môn, 3.427 Lớp HP và thời khóa biểu (26 cảnh báo về dữ liệu cũ như khóa trùng, thời khóa biểu sai "
                   "dạng, đều đã xử lý theo quy tắc của script); Học kỳ 252 có 206 phân vùng Lớp HP, 42 Kho Môn, 206 Nhóm "
                   "Trao đổi trực tuyến, 1.415 lượt xếp SV, GV vào lớp, 7 người giám sát môn và 10 đăng ký Môn chờ xếp lớp, "
                   "ghi song song iDAccountProject cho AI-LMS (EDU_LEGACY_SYNC=true). Đối chiếu bằng reconcile.py ngay sau "
                   "đó không còn khác biệt. Lớp chưa có SV trong AI-LMS vẫn có phân vùng và nhóm, chưa có thành viên.")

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
