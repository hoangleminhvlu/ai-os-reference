# -*- coding: utf-8 -*-
"""TL1 bản 0.29 (08/12/2026): ứng dụng Windows, Android 6.12.8.
- Một ứng dụng cho cả Doanh nghiệp và Giáo dục: mục Lớp Học phần chỉ hiện khi AI Gateway của Tổ chức bật Bản Giáo dục (TL3).
- Sửa trang trắng khi tải lại trang có đường dẫn nhiều cấp; ứng dụng Windows mở liên kết ngoài bằng trình duyệt mặc định.
- Trang bìa; mục "Những điểm mới trong bản 0.29"; mục 2.8 (tên tệp, đoạn dẫn, hộp Lưu ý); 10.1; 12.1 (3 câu hỏi).
Đầu vào: TL1 bản 0.28 ĐÃ điền mục lục. Đầu ra: bản 0.29 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v029.py <TL1_v028.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import new_section, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE, OLD, VER = "08/12/2026", "6.12.6", "6.12.8"


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.29, bản dự thảo ngày {DATE} (cập nhật bản 0.28: ứng dụng Windows, Android {VER}, một ứng dụng cho cả "
                 "Doanh nghiệp và Giáo dục)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 "AI Workspace Web và AI Platform nhánh main ngày 06/12/2026 (đã triển khai tại AI-TECH Center ngày "
                 f"06/12/2026, có chế độ Tự động), ứng dụng Windows và Android {VER} (nhánh main ngày {DATE}, đã gồm Bản Giáo "
                 "dục, xem TL3)")

    new_section(doc, "Những điểm mới trong bản 0.28", "Những điểm mới trong bản 0.29",
                f"So với bản 0.28, ứng dụng Windows, Android {VER} (vẫn là bản thử nghiệm, nhãn [[ĐANG PHÁT TRIỂN]]) dùng chung "
                "cho mọi Tổ chức, kể cả Tổ chức chạy Bản Giáo dục:",
                "So với bản 0.27, mục 2.8 ghi kết quả thử ứng dụng",
                "Kết quả thử ứng dụng 6.12.6 trên Windows 11",
                [("Một ứng dụng cho cả Doanh nghiệp và Giáo dục: mục **Lớp Học phần** chỉ hiện khi Tổ chức bật Bản Giáo dục",
                  "2.8, 10.1, 12.1"),
                 ("Ứng dụng Windows mở liên kết ngoài bằng trình duyệt mặc định", "2.8, 12.1"),
                 ("Sửa trang trắng khi mở lại trang có đường dẫn nhiều cấp (một Lớp Học phần, Lưu trữ nhóm)", "12.1"),
                 (f"Kết quả thử ứng dụng {VER} trên Windows 11 và Android", "2.8")])

    # 2.8: tên tệp và đoạn dẫn
    tb = doc.find(f"iThunder-AI-Workspace-{OLD}-Windows-x64-setup.exe", "tbl")
    doc.replace_in(tb, f"iThunder-AI-Workspace-{OLD}-Windows-x64-setup.exe", f"iThunder-AI-Workspace-{VER}-Windows-x64-setup.exe")
    doc.replace_in(tb, f"iThunder-AI-Workspace-{OLD}-Android.apk", f"iThunder-AI-Workspace-{VER}-Android.apk")
    p = doc.find("Ngoài trình duyệt web, bạn có thể dùng AI Workspace như một ứng dụng", "p")
    doc.set_para(p,
                 "Ngoài trình duyệt web, bạn có thể dùng AI Workspace như một ứng dụng cài trên máy tính Windows 11 hoặc điện "
                 "thoại Android [[ĐANG PHÁT TRIỂN]]. Ứng dụng có cùng giao diện và chức năng như trên trình duyệt; điểm khác là "
                 "bạn chọn Tổ chức ngay trên màn hình đăng nhập (mục 2.4). Mọi Tổ chức dùng chung một ứng dụng: từ bản "
                 f"{VER}, khi Tổ chức đã bật Bản Giáo dục (như Khoa Công nghệ Thông tin), thanh bên trái có thêm mục **Lớp Học "
                 "phần** (xem TL3); Tổ chức khác không thấy mục này. Liên kết tới trang ngoài (trong câu trả lời AI, trang tải "
                 "ứng dụng…) mở bằng trình duyệt mặc định của máy. "
                 f"Bản thử nghiệm {VER} cho Windows và Android tải được từ trang phát hành "
                 "https://github.com/hoangleminhvlu/ai-workspace/releases/latest. Thông báo trước trang Đăng nhập của bản Web "
                 "cũng dẫn tới trang này (mục 2.4). Ứng dụng chưa có trên Microsoft Store, Google Play.",
                 note="2.8: đoạn dẫn (một ứng dụng, Lớp Học phần, liên kết ngoài)")
    for needle in (f"iThunder-AI-Workspace-{OLD}-Windows.zip (Windows) hoặc",
                   f"iThunder-AI-Workspace-{OLD}-Windows-x64-setup.exe (Windows) hoặc",
                   f"Tải và giải nén iThunder-AI-Workspace-{OLD}-Windows.zip",
                   f"Tải và giải nén iThunder-AI-Workspace-{OLD}-Android.zip"):
        el = doc.find(needle, "p")
        for t_el in el.iter():
            if t_el.tag.endswith("}t") and t_el.text and OLD in t_el.text:
                t_el.text = t_el.text.replace(OLD, VER)
        doc.changes.append(f"2.8: {OLD} -> {VER} ({needle[:40]})")

    box = doc.find("Bản thử nghiệm đã được kiểm tra cài đặt, gỡ cài đặt", "tbl")
    doc.set_note(box,
                 "Bản thử nghiệm đã được kiểm tra cài đặt, gỡ cài đặt, cài bản mới đè lên bản cũ, mở ứng dụng, kết nối AI Gateway "
                 f"và hiển thị màn hình làm việc. Bản {VER} đã thử ngày {DATE} trên bản build cùng mã nguồn với gói phát hành, "
                 "với AI Gateway giả lập và dữ liệu mẫu: trên **Windows 11** và **Android** (máy ảo Android 16), mục Lớp Học "
                 "phần hiện khi Tổ chức bật Bản Giáo dục và ẩn khi không bật; mở lại trang một Lớp Học phần hiện đúng; liên kết "
                 "ngoài mở bằng trình duyệt; trên Android, nút chọn tệp nộp bài mở trình chọn tệp của máy. Chưa chạy chính bộ "
                 f"cài, tệp .apk của gói {VER} trên máy; các phần khác giữ như bản {OLD} (bộ cài cài đè bản cũ, giữ nguyên Tổ "
                 "chức đã chọn và các tùy chọn). Đăng nhập bằng tài khoản thật, quét khuôn mặt bằng camera thật, gọi thoại và "
                 "video trên ứng dụng, điện thoại thật đang được kiểm thử thêm. Nếu gặp lỗi, hãy báo Quản trị viên kèm ảnh chụp "
                 "màn hình và phiên bản ứng dụng.")

    # 10.1: Bản Giáo dục
    p = doc.find("Ranh giới: AI không tự quyết định điểm số", "p")
    doc.para_after(p, p,
                   "Trường, khoa cần quản lý đào tạo trên AI OS (Lớp Học phần, đăng ký học phần, bài tập và chấm AI, thi, tốt "
                   "nghiệp, thực tập, DevOps Lab) dùng **Bản Giáo dục** [[ĐÃ CÓ]], đang dùng thử tại Khoa Công nghệ Thông tin. "
                   "Bản này dùng cùng ứng dụng AI Workspace; hướng dẫn chi tiết ở TL3 \"Hướng dẫn Bản Giáo dục\".")
    doc.changes.append("10.1: đoạn Bản Giáo dục")

    # 12.1: ba câu hỏi mới sau "Ứng dụng trên máy tính, điện thoại có khác bản web không?"
    faq = doc.table("Ứng dụng trên máy tính, điện thoại có khác bản web không?")
    r = doc.find_row(faq, "Ứng dụng trên máy tính, điện thoại có khác bản web không?")
    rows = [
        ("Không thấy mục Lớp Học phần?",
         "Mục này chỉ hiện khi Tổ chức đã bật Bản Giáo dục (TL3). Nếu Tổ chức của bạn đã bật: dùng ứng dụng từ bản "
         f"{VER} hoặc bản Web của Tổ chức, đăng xuất rồi đăng nhập lại."),
        ("Bấm liên kết trong ứng dụng Windows không mở được trang?",
         f"Ứng dụng {OLD} trở về trước không mở liên kết ngoài. Từ bản {VER}, liên kết mở bằng trình duyệt mặc định; hãy cài "
         "bản mới (mục 2.8)."),
        ("Mở lại hoặc tải lại trang thì ra trang trắng?",
         f"Gặp ở trang có đường dẫn nhiều cấp (một Lớp Học phần, Lưu trữ nhóm). Ứng dụng {VER} đã sửa. Trên bản Web chưa cập "
         "nhật, quay về trang chủ AI Workspace rồi mở lại trang đó từ thanh bên trái."),
    ]
    after = r
    for q, a in rows:
        after = doc.add_row(faq, [f"**{q}**", a], like=r, after=after, note=f"12.1: {q}")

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
