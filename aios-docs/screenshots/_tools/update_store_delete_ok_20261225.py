# -*- coding: utf-8 -*-
"""TL2 0.41, TL3 0.22 (25/12/2026): đã xóa được tệp trong Kho Dữ liệu bằng tài khoản người dùng thật tại VLU-CNTT. TL1 không đổi.
Đầu vào: thư mục chứa hai tệp .docx bản trước (ĐÃ điền mục lục). Đầu ra: <thư mục ra>/<tên>.src.docx, sau đó chạy build_toc.py TL2 TL3.
    python update_store_delete_ok_20261225.py <thư mục bản trước> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import update_aitech_20261222 as base  # noqa: E402
from doc_versioning import new_section  # noqa: E402
from update_aitech_20261222 import T2, T3, fix  # noqa: E402

DATE = "25/12/2026"
base.DATE = DATE
WHAT = "đã xóa được tệp trong Kho bằng tài khoản người dùng thật tại VLU-CNTT"


def tl2(src, dst):
    doc = base.start(src, "0.41", "0.40", WHAT)
    fix(doc, "Cập nhật đêm 24 rạng sáng 25/12/2026 tại cả 9 Tổ chức",
        ("Chưa thử xóa, tải tệp lên bằng tài khoản người dùng thật.",
         f"Ngày {DATE}, tại VLU-CNTT, người dùng thật đã xóa được tệp trong Kho Dữ liệu."))
    new_section(doc, "Những điểm mới trong bản 0.40", "Những điểm mới trong bản 0.41",
                f"Ngày {DATE}, bổ sung kết quả thử bằng tài khoản người dùng thật tại VLU-CNTT:",
                "Giao diện AI Workspace 6.12.11 được sắp xếp lại",
                "Metadata từng tệp theo mẫu (Dublin Core, Công văn đến / đi",
                [("Xóa tệp trong Kho Dữ liệu bằng tài khoản người dùng thật: đã xóa được", "9.4")])
    doc.save(dst)
    return doc


def tl3(src, dst):
    doc = base.start(src, "0.22", "0.21", WHAT)
    fix(doc, "Đêm 24/12/2026, VLU-CNTT và VLSC được cập nhật lên AI Platform Bản Giáo dục 6d059b7",
        ("Chưa thử bằng tài khoản người dùng thật.",
         f"Ngày {DATE}, tại VLU-CNTT, người dùng thật đã xóa được tệp trong Kho Dữ liệu."))
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    for f, name in ((tl2, T2), (tl3, T3)):
        d = f(os.path.join(src, name), os.path.join(out, name[:-5] + ".src.docx"))
        print(f.__name__, len(d.changes), "thay đổi")
