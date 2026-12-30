# -*- coding: utf-8 -*-
"""TL3 bản 0.8 (07/12/2026): kết quả thử thẻ Đăng ký học phần trên giao diện Web thật của VLU-CNTT bằng một tài khoản sinh
viên (đăng ký, đổi lớp, cảnh báo trùng lịch, lớp đủ sĩ số, rút môn, Lớp của tôi). Sửa ô Phiên bản, viết lại đoạn kết quả thử
ở 5.2. Đầu vào: TL3 bản 0.7 ĐÃ điền mục lục. Đầu ra: bản 0.8 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép
vào _tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v08.py <TL3_v07.docx> <thư mục ra>"""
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
                 f"0.8, bản dự thảo ngày {DATE} (cập nhật bản 0.7: đã thử thẻ Đăng ký học phần trên Web tại VLU-CNTT)")

    p = doc.find("Đã thử ngày 07/12/2026 trên hệ thống thật bằng một tài khoản sinh viên", "p")
    doc.set_para(p,
                 f"Đã thử ngày {DATE} trên hệ thống thật bằng một tài khoản sinh viên, cả qua API và trên giao diện Web "
                 "(thẻ Đăng ký học phần, mục 2.2): thẻ báo đang trong thời hạn đăng ký; đăng ký một lớp lý thuyết kèm nhóm "
                 "thực hành; đổi sang lớp khác của cùng môn (lớp cũ được rút trong cùng thao tác, số SV mỗi lớp cập nhật "
                 "ngay); lớp trùng lịch hiện cảnh báo, nhóm thực hành đủ sĩ số không chọn được, AI Platform cũng từ chối "
                 "kèm lý do nếu vẫn gửi yêu cầu; rút môn có hộp xác nhận; thẻ Lớp của tôi khớp sau mỗi bước. Phân vùng Lớp "
                 "HP, iDAccountProject và Nhóm Trao đổi trực tuyến của lớp được cập nhật theo; sau khi rút, tài khoản trở về "
                 "đúng như trước khi thử, chỉ còn các dòng nhật ký thao tác. Phiên thử được nạp sẵn, nên bước đăng nhập "
                 "PassCode và FaceID không nằm trong lần thử này.",
                 note="5.2: kết quả thử trên Web")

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
