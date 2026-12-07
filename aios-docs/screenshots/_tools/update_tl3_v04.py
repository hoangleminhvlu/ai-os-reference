# -*- coding: utf-8 -*-
"""TL3 bản 0.4 (07/12/2026): Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa CNTT (VLU-CNTT) để người dùng
đánh giá (AI Platform nhánh edu-edition 52eabe7, Web bbbc904, đã hợp nhất nhánh main). Chương 1–4 chuyển nhãn ĐÃ CÓ;
DevOps Lab và chuyển đổi tệp / lịch sử từ AI-LMS giữ ĐANG PHÁT TRIỂN (chưa thử trên máy chủ Lab, máy chủ tệp AI-LMS thật).
Đầu vào: TL3 bản 0.3 ĐÃ điền mục lục. Đầu ra: bản 0.4 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v04.py <TL3_v03.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import flip_label, unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE, APP = "07/12/2026", "6.12.6"
SITE = "AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, https://ai-tech.vlu.edu.vn)"


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.4, bản dự thảo ngày {DATE} (cập nhật bản 0.3: Bản Giáo dục đã triển khai dùng thử tại VLU-CNTT)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 "AI Platform và AI Workspace nhánh edu-edition ngày 07/12/2026 (đã hợp nhất nhánh main có chế độ Tự động; "
                 "iThunder-AI-OS PR #13, ai-workspace PR #27), Bản Giáo dục EDITION=edu, đã triển khai dùng thử tại "
                 f"{SITE} ngày {DATE} để người dùng đánh giá. AI-TECH Center chạy Bản Doanh nghiệp nhánh main; ứng dụng "
                 f"Windows, Android {APP} chưa có mục Giáo dục")

    doc.set_note(doc.find("Mọi chức năng trong tài liệu này đang ở nhãn", "tbl"),
                 f"Từ ngày {DATE}, Bản Giáo dục chạy dùng thử tại {SITE} để người dùng đánh giá, nên các chức năng ở chương "
                 "1 đến 4 mang nhãn [[ĐÃ CÓ]]. Nhánh edu-edition chưa hợp nhất vào nhánh chính: góp ý trong thời gian "
                 "đánh giá có thể làm thay đổi giao diện. DevOps Lab (mục 2.7, 3.7, 5.3) và chuyển đổi tệp, lịch sử từ "
                 "AI-LMS (mục 5.4 đến 5.7) giữ nhãn [[ĐANG PHÁT TRIỂN]]: đã kiểm thử tự động và thử với dữ liệu mẫu, "
                 "chưa chạy trên máy chủ Lab và máy chủ tệp AI-LMS thật.",
                 note="Hộp Lưu ý đầu tài liệu: nhãn theo chương")

    flip_label(doc, "Bản Giáo dục & Nghiên cứu (EDU) là một phiên bản của iThunder AI OS")

    doc.set_note(doc.find("Tài liệu mô tả mã nguồn nhánh edu-edition", "tbl"),
                 f"Bản Giáo dục đã triển khai dùng thử tại {SITE} ngày {DATE} (AI Platform và bản Web nhánh edu-edition, "
                 "đã gồm mọi chức năng của nhánh chính như chế độ Tự động). Các Tổ chức khác, kể cả AI-TECH Center, "
                 f"vẫn chạy Bản Doanh nghiệp. Ứng dụng Windows, Android {APP} build từ nhánh main nên chưa có mục Lớp Học "
                 "phần, DevOps Lab, Lưu trữ AI-LMS; trong thời gian đánh giá, hãy dùng bản Web.",
                 note="Hộp Lưu ý 1.1: đã triển khai dùng thử")

    p = doc.find("Trên máy chủ AI Platform của Tổ chức giáo dục", "p")
    doc.para_after(doc.find("EDU_LEGACY_SYNC", "tbl"), p,
                   f"Tại VLU-CNTT, Bản Giáo dục được bật ngày {DATE} bằng gói triển khai: kiểm tra đúng Tổ chức và phiên "
                   "bản đang chạy, sao lưu mã và .env, chép mã mới, đặt EDITION=edu, khởi động lại, tự kiểm tra và tự quay lui "
                   "khi có lỗi; bản Web chỉ thay index.html và thêm tệp mới, không đụng config.js. Danh mục và Lớp HP được "
                   "nhập theo mục 5.2, mỗi bước chạy thử trước rồi mới ghi.")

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
