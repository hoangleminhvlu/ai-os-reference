# -*- coding: utf-8 -*-
"""TL3 bản 0.6 (07/12/2026): mở đăng ký học phần Học kỳ 252 tại VLU-CNTT (07/12/2026 17:02 – 20/12/2026 23:59) và sĩ số
mặc định của 206 Lớp HP. Sửa ô Phiên bản, hộp Lưu ý 1.1, thêm đoạn sau kết quả nhập ở 5.2.
Đầu vào: TL3 bản 0.5 ĐÃ điền mục lục. Đầu ra: bản 0.6 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v06.py <TL3_v05.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE, APP = "07/12/2026", "6.12.6"
SITE = "AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, https://ai-tech.vlu.edu.vn)"
REG = "từ 17:02 ngày 07/12/2026 đến 23:59 ngày 20/12/2026"


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.6, bản dự thảo ngày {DATE} (cập nhật bản 0.5: mở đăng ký học phần Học kỳ 252 tại VLU-CNTT)")

    doc.set_note(doc.find("Bản Giáo dục đã triển khai dùng thử tại", "tbl"),
                 f"Bản Giáo dục đã triển khai dùng thử tại {SITE} ngày {DATE} (AI Platform và bản Web nhánh edu-edition, "
                 "đã gồm mọi chức năng của nhánh chính như chế độ Tự động), có dữ liệu đào tạo thật: danh mục từ AI-LMS và "
                 "Lớp HP, người học của Học kỳ 252 (mục 5.2). Đăng ký học phần Học kỳ 252 (mục 2.2) mở "
                 f"{REG}. Các Tổ chức khác, kể cả AI-TECH Center, vẫn chạy Bản Doanh nghiệp. Ứng dụng Windows, Android "
                 f"{APP} build từ nhánh main nên chưa có mục Lớp Học phần, DevOps Lab, Lưu trữ AI-LMS; trong thời gian "
                 "đánh giá, hãy dùng bản Web.",
                 note="Hộp Lưu ý 1.1: mở đăng ký HK252")

    res = doc.find("Kết quả nhập tại VLU-CNTT ngày", "p")
    doc.para_after(res, res,
                   f"Sau khi nhập, Quản trị đào tạo mở đăng ký học phần Học kỳ 252 {REG} (học kỳ vẫn ở trạng thái Đang "
                   "dạy) và đặt sĩ số cho cả 206 Lớp HP, vì AI-LMS không lưu sĩ số: lớp lý thuyết 60, nhóm thực hành 30; "
                   "12 lớp đang có nhiều SV hơn mức này lấy đúng số SV hiện có (đã đủ chỗ). Người giám sát môn chỉnh sĩ số ở "
                   "thẻ Quản lý lớp (mục 4.1), Quản trị đào tạo đổi thời hạn ở thẻ Quản trị đào tạo (mục 4.4).")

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
