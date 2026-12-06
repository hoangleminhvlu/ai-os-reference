# -*- coding: utf-8 -*-
"""TL1 bản 0.28 (06/12/2026): kết quả thử ứng dụng 6.12.6 trên Windows 11 (bộ cài cài đè bản cũ, ứng dụng, chế độ Tự động,
Cỡ chữ) và Android (APK cài đè 6.11.30 trên máy ảo Android 16, chế độ Tự động).
- Trang bìa; mục "Những điểm mới trong bản 0.28"; hộp Lưu ý ở 2.8.
Đầu vào: TL1 bản 0.27 ĐÃ điền mục lục. Đầu ra: bản 0.28 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v028.py <TL1_v027.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import new_section, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE, VER = "06/12/2026", "6.12.6"


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.28, bản dự thảo ngày {DATE} (cập nhật bản 0.27: kết quả thử ứng dụng {VER} trên Windows và Android)")
    new_section(doc, "Những điểm mới trong bản 0.27", "Những điểm mới trong bản 0.28",
                f"So với bản 0.27, mục 2.8 ghi kết quả thử ứng dụng Windows, Android {VER} ngày {DATE}; ứng dụng vẫn là bản "
                "thử nghiệm nên giữ nhãn [[ĐANG PHÁT TRIỂN]]:",
                "Chế độ Tự động đã chạy trên AI Workspace của AI-TECH Center",
                "Lựa chọn Tự động (AI Gateway chọn mô hình) trong danh sách mô hình",
                [(f"Kết quả thử ứng dụng {VER} trên Windows 11 (bộ cài, chế độ Tự động, Cỡ chữ) và Android", "2.8")])

    box = doc.find("Bản thử nghiệm đã được kiểm tra cài đặt, gỡ cài đặt", "tbl")
    doc.set_note(box,
                 "Bản thử nghiệm đã được kiểm tra cài đặt, gỡ cài đặt, cài bản mới đè lên bản cũ, mở ứng dụng, kết nối AI Gateway "
                 f"và hiển thị màn hình làm việc. Bản {VER} đã thử ngày {DATE}: trên **Windows 11**, bộ cài cài đè bản cũ, giữ "
                 "nguyên Tổ chức đã chọn và các tùy chọn, cập nhật lối tắt Start Menu và Desktop; ứng dụng kết nối AI Gateway, "
                 "chọn chế độ Tự động và nhận câu trả lời (dữ liệu giả lập), nút Cỡ chữ. Trên **Android** (máy ảo Android 16), "
                 "tệp .apk cài đè bản 6.11.30, ứng dụng kết nối AI Gateway, chọn chế độ Tự động và nhận câu trả lời (dữ liệu giả "
                 "lập). Trên cả hai, lựa chọn Tự động được giữ sau khi mở lại ứng dụng (trên Windows, cả cỡ chữ). Đăng nhập bằng "
                 "tài khoản thật, "
                 "quét khuôn mặt bằng camera thật, gọi thoại và video trên ứng dụng, điện thoại thật đang được kiểm thử thêm. "
                 "Nếu gặp lỗi, hãy báo Quản trị viên kèm ảnh chụp màn hình và phiên bản ứng dụng.")

    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = tl1(src, os.path.join(out, T1[:-5] + ".src.docx"))
    print("tl1", len(d.changes), "thay đổi")
    for c in d.changes:
        if c != "-":
            print("  -", c)
