# -*- coding: utf-8 -*-
"""TL3 bản 0.7 (07/12/2026): kết quả thử đăng ký học phần Học kỳ 252 trên hệ thống thật VLU-CNTT bằng một tài khoản sinh
viên (gọi API như bản Web): đăng ký, đổi lớp, chặn trùng lịch, chặn lớp đủ sĩ số, rút môn. Sửa ô Phiên bản, thêm đoạn ở 5.2.
Đầu vào: TL3 bản 0.6 ĐÃ điền mục lục. Đầu ra: bản 0.7 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v07.py <TL3_v06.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE = "07/12/2026"


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.7, bản dự thảo ngày {DATE} (cập nhật bản 0.6: kết quả thử đăng ký học phần Học kỳ 252 tại VLU-CNTT)")

    reg = doc.find("Sau khi nhập, Quản trị đào tạo mở đăng ký học phần Học kỳ 252", "p")
    doc.para_after(reg, reg,
                   f"Đã thử ngày {DATE} trên hệ thống thật bằng một tài khoản sinh viên, gọi cùng API với bản Web (mục 2.2): "
                   "đăng ký một lớp lý thuyết kèm nhóm thực hành; đổi sang lớp khác của cùng môn (lớp cũ được rút trong cùng "
                   "thao tác); lớp trùng lịch và nhóm thực hành đã đủ sĩ số bị chặn kèm lý do; rút môn. Sau mỗi bước, phân vùng "
                   "Lớp HP, iDAccountProject và Nhóm Trao đổi trực tuyến của lớp được cập nhật theo; sau khi rút, tài khoản trở "
                   "về đúng như trước khi thử, chỉ còn các dòng nhật ký thao tác. Giao diện thẻ Đăng ký học phần chưa được thử "
                   "với tài khoản thật.")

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
