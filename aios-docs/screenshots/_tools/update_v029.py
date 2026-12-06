# -*- coding: utf-8 -*-
"""TL2 bản 0.29 (06/12/2026): kết quả kiểm tra bộ phát hành 6.12.6 ở mục 4.6 (bộ cài Windows chạy /S nâng bản đã cài,
ứng dụng điều khiển qua CDP với thư mục dữ liệu riêng, chế độ Tự động với AI Gateway giả lập; APK trên máy ảo Android 16).
- Trang bìa; mục "Những điểm mới trong bản 0.29"; hộp Lưu ý cuối mục 4.6.
Đầu vào: TL2 bản 0.28 ĐÃ điền mục lục. Đầu ra: bản 0.29 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v029.py <TL2_v028.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import new_section, unfill_toc  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
DATE = "06/12/2026"
LAST = "(router Trao đổi trực tuyến thật)."
ADD = (" Ngày 06/12/2026, bộ phát hành 6.12.6 (build từ ai-workspace main 265d81d và PR #29 bằng release.sh --windows / "
       "--android; hai ZIP đóng gói lại kèm TL1 0.28, bộ cài và APK giữ nguyên): bộ cài Windows chạy im lặng (/S) trên Windows "
       "11, nâng bản đã cài lên 6.12.6 (DisplayVersion trong HKCU Uninstall, lối tắt Start Menu và Desktop), giữ nguyên dữ "
       "liệu WebView2 (Tổ chức đã chọn, tùy chọn). Exe trích từ bộ cài bằng 7z (chỉ khác dấu loại gói NSS do Tauri ghi) chạy "
       "với WEBVIEW2_USER_DATA_FOLDER riêng, điều khiển qua CDP: kết nối AI Gateway thật; với AI Gateway giả lập (dữ liệu mẫu, "
       "/api/models có auto, rag-stream trả meta.route) chọn Tự động gửi aimodel = auto, hiện nhãn Tự động · Lập trình và "
       "khuyến cáo; Cỡ chữ 120% và lựa chọn Tự động được giữ sau khi mở lại. APK (versionCode 61206, chứng thư 394558b8…) cài "
       "đè 6.11.30 trên máy ảo Android 16 (KVM), cùng kết quả với chế độ Tự động. Khi kiểm tra từ WSL, đường dẫn /mnt/c có thể "
       "trả thông tin tệp cũ: đối chiếu bằng PowerShell (Get-FileHash). Chưa kiểm tra đăng nhập tài khoản thật, camera, gọi "
       "thoại / video, điện thoại thật.")


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.29, bản dự thảo ngày {DATE} (cập nhật bản 0.28: kết quả kiểm tra bộ phát hành 6.12.6)")
    new_section(doc, "Những điểm mới trong bản 0.28", "Những điểm mới trong bản 0.29",
                f"So với bản 0.28, mục 4.6 ghi kết quả kiểm tra bộ phát hành 6.12.6 ngày {DATE} trên Windows 11 và máy ảo "
                "Android 16; ứng dụng máy trạm vẫn là bản thử nghiệm:",
                "AI-TECH Center đã triển khai AI Platform (iThunder-AI-OS main 4b9af6e)",
                "Chế độ Tự động đã chạy tại AI-TECH Center: phân loại câu hỏi",
                [("Kết quả kiểm tra bộ phát hành 6.12.6: bộ cài Windows, ứng dụng qua CDP, chế độ Tự động, APK trên máy ảo",
                  "4.6")])

    box = doc.find("Đã kiểm tra ngày 21/11/2026 với bộ phát hành 6.11.21", "tbl")
    doc.replace_in(box, LAST, LAST + ADD, note="4.6: thêm kết quả kiểm tra 6.12.6")

    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = tl2(src, os.path.join(out, T2[:-5] + ".src.docx"))
    print("tl2", len(d.changes), "thay đổi")
    for c in d.changes:
        if c != "-":
            print("  -", c)
