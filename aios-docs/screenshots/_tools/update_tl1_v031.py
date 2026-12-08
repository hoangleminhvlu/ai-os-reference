# -*- coding: utf-8 -*-
"""TL1 bản 0.31 (08/12/2026): ứng dụng Windows, Android 6.12.9 (ai-workspace PR #33, #34).
- Người dùng tự nhập địa chỉ AI Gateway của Tổ chức; ứng dụng không còn ô "Chọn Tổ chức", không tự vào AI-TECH Center.
- Địa chỉ ghi nhớ sau lần đăng nhập thành công: FaceID khi Tổ chức đã chấp nhận thiết bị, hoặc PassCode trong thời hạn PassTime.
- Trang bìa; mục "Những điểm mới trong bản 0.31"; 2.1; 2.4; 2.8 (đoạn dẫn, tên tệp, hộp Lưu ý, Bước 4, Ảnh màn hình 6, 7);
  12.1; 12.2.
Đầu vào: TL1 bản 0.30 ĐÃ điền mục lục. Đầu ra: bản 0.31 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v031.py <TL1_v030.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import insert_picture, new_section, renumber_shots, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
SHOTS = os.path.dirname(HERE)
DATE, OLD, VER = "08/12/2026", "6.12.8", "6.12.9"
LBL = "[[ĐANG PHÁT TRIỂN]]"


def swap_picture(doc, caption_needle, img, title, width_cm):
    """Thay ảnh và chú thích (ảnh mới có tỉ lệ khác ảnh cũ nên chèn ảnh mới, xóa ảnh cũ)."""
    cap_old = doc.find(caption_needle, "p")
    pic_old = cap_old.getprevious()
    insert_picture(doc, pic_old.getprevious(), img, title, width_cm, caption_needle)
    pic_old.getparent().remove(pic_old)
    cap_old.getparent().remove(cap_old)


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.31, bản dự thảo ngày {DATE} (cập nhật bản 0.30: ứng dụng Windows, Android {VER}, người dùng tự nhập "
                 "địa chỉ AI Gateway của Tổ chức)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 "AI Platform nhánh main ngày 06/12/2026 (đã triển khai tại AI-TECH Center ngày 06/12/2026, có chế độ Tự "
                 f"động); AI Workspace Web nhánh main ngày {DATE} (bản Web đóng lại, chưa triển khai); ứng dụng Windows và "
                 f"Android {VER} (nhánh main ngày {DATE}, đã gồm Bản Giáo dục, xem TL3)")

    new_section(doc, "Những điểm mới trong bản 0.30", "Những điểm mới trong bản 0.31",
                f"So với bản 0.30, ứng dụng Windows, Android {VER} (vẫn là bản thử nghiệm, nhãn {LBL}) không còn danh sách "
                "Tổ chức để chọn; người dùng tự nhập địa chỉ AI Gateway do Quản trị viên của Tổ chức cung cấp:",
                "So với bản 0.29, bản Web của AI Workspace đóng lại",
                "Mở lại bản Web cho một Tổ chức khi cần",
                [("Lần đầu mở ứng dụng: nhập địa chỉ AI Gateway; không còn ô **Chọn Tổ chức**, không tự vào AI Workspace "
                  "của AI-TECH Center", "2.1, 2.4, 2.8, 12.1"),
                 ("Địa chỉ được ghi nhớ sau lần đăng nhập thành công: quét FaceID khi Tổ chức đã chấp nhận thiết bị, hoặc "
                  "PassCode trong thời hạn PassTime", "2.4"),
                 (f"Bộ cài, tệp cài đặt {VER}; ảnh màn hình đăng nhập mới của ứng dụng", "2.8")])

    # 2.1
    p = doc.find("Địa chỉ AI Gateway do Quản trị viên của Tổ chức cung cấp: dạng https://<tên miền>.vn", "p")
    doc.set_para(p,
                 "Địa chỉ AI Gateway do Quản trị viên của Tổ chức cung cấp: dạng https://<tên miền>.vn qua Internet, hoặc "
                 "http://<địa chỉ IP>:<cổng> trong mạng nội bộ. Bạn nhập địa chỉ này ở lần đầu mở ứng dụng (mục 2.4); ứng "
                 "dụng không có danh sách Tổ chức sẵn. Mở địa chỉ AI Workspace của Tổ chức bằng trình duyệt, bạn thấy trang "
                 "giới thiệu kèm địa chỉ AI Gateway để nhập trong ứng dụng, hoặc thông báo khuyến nghị cài ứng dụng nếu Tổ "
                 "chức chưa đóng bản Web (mục 2.4).", note="2.1: địa chỉ AI Gateway")

    # 2.4: khung Tổ chức
    p = doc.find("Trước khi nhập PassCode, hãy xem khung AI Workspace của Tổ chức trên màn hình đăng nhập", "p")
    doc.set_para(p,
                 "Trước khi nhập PassCode, hãy xem khung **AI Workspace của Tổ chức** trên màn hình đăng nhập: khung cho "
                 "biết tên, mã Tổ chức và máy chủ mà bạn sắp đăng nhập. Nếu đây không phải Tổ chức của bạn:",
                 note="2.4: khung Tổ chức")
    p = doc.find("AI Gateway chạy trên Internet: chọn Tổ chức của bạn trong danh sách Chọn Tổ chức rồi bấm Chuyển.", "p")
    doc.set_para(p,
                 "Trên ứng dụng: bấm **Nhập địa chỉ AI Gateway khác**, nhập địa chỉ do Quản trị viên Tổ chức của bạn cung "
                 "cấp rồi bấm **Kết nối**.", note="2.4: đổi Tổ chức trên ứng dụng")
    p = doc.find("AI Gateway nội bộ (mạng của Tổ chức): hãy mở đúng địa chỉ do Quản trị viên Tổ chức", "p")
    doc.set_para(p,
                 "Trên bản Web chưa đóng: hãy mở đúng địa chỉ AI Workspace do Quản trị viên Tổ chức của bạn cung cấp.",
                 note="2.4: đổi Tổ chức trên bản Web")

    # 2.4: ứng dụng
    p = doc.find("Lần đầu mở, ứng dụng tự vào AI Workspace của AI-TECH Center.", "p")
    doc.set_para(p,
                 f"Lần đầu mở (từ bản {VER}), màn hình đăng nhập chỉ có ô nhập địa chỉ AI Gateway: nhập địa chỉ do Quản "
                 "trị viên của Tổ chức cung cấp, dạng https://<tên miền>.vn qua Internet hoặc http://<địa chỉ IP>:<cổng> "
                 "trong mạng nội bộ, rồi bấm **Kết nối**. Ứng dụng không có danh sách Tổ chức sẵn; trang web AI Workspace "
                 "của Tổ chức cũng hiện địa chỉ này, kèm nút **Sao chép**.", note="2.4: lần đầu mở ứng dụng")
    p = doc.find("Tổ chức của bạn không có trong danh sách (ví dụ máy chủ chỉ chạy trong mạng nội bộ", "p")
    doc.set_para(p,
                 "Ô nhập che ký tự; bấm biểu tượng con mắt để xem khi gõ. Kết nối được, khung **AI Workspace của Tổ chức** "
                 "hiện tên, mã Tổ chức; muốn vào Tổ chức khác, bấm **Nhập địa chỉ AI Gateway khác**.",
                 note="2.4: ô nhập, đổi Tổ chức")
    p = doc.find("Tổ chức đã chọn được ghi nhớ sau khi bạn đăng nhập thành công", "p")
    doc.set_para(p,
                 "Địa chỉ được ghi nhớ sau khi bạn đăng nhập thành công: quét FaceID xong (lần đầu trên thiết bị mới, Tổ "
                 "chức chấp nhận thiết bị khi bạn nhập mã xác nhận gửi tới Email, mục 2.5), hoặc nhập PassCode khi thời hạn "
                 "PassTime còn hiệu lực (kể cả trên thiết bị mới, không phải quét khuôn mặt). Lần sau ứng dụng vào thẳng Tổ "
                 "chức đó và không hiển thị lại địa chỉ. Đã đăng nhập bằng bản 6.12.8 trở về trước: cài bản mới đè lên, ứng "
                 "dụng vẫn nhớ Tổ chức của bạn.", note="2.4: ghi nhớ địa chỉ")
    p = doc.find("ô nhập địa chỉ hiện ra để bạn chọn lại nếu cần.", "p")
    doc.replace_in(p, "ô nhập địa chỉ hiện ra để bạn chọn lại nếu cần.", "ô nhập địa chỉ hiện ra để bạn nhập lại nếu cần.")

    # 2.8: đoạn dẫn
    p = doc.find("Ngoài trình duyệt web, bạn có thể dùng AI Workspace như một ứng dụng", "p")
    doc.set_para(p,
                 "Ngoài trình duyệt web, bạn có thể dùng AI Workspace như một ứng dụng cài trên máy tính Windows 11 hoặc điện "
                 f"thoại Android {LBL}. Ứng dụng có cùng giao diện và chức năng như trên trình duyệt; điểm khác là bạn nhập "
                 "địa chỉ AI Gateway của Tổ chức ngay trên màn hình đăng nhập (mục 2.4). Mọi Tổ chức dùng chung một ứng dụng: "
                 "từ bản 6.12.8, khi Tổ chức đã bật Bản Giáo dục (như Khoa Công nghệ Thông tin), thanh bên trái có thêm mục "
                 "**Lớp Học phần** (xem TL3); Tổ chức khác không thấy mục này. Liên kết tới trang ngoài (trong câu trả lời AI, "
                 "trang tải ứng dụng…) mở bằng trình duyệt mặc định của máy. "
                 f"Bản thử nghiệm {VER} cho Windows và Android tải được từ trang phát hành "
                 "https://github.com/hoangleminhvlu/ai-workspace/releases/latest. Trang web AI Workspace của Tổ chức (bản Web "
                 "đã đóng) và thông báo trước trang Đăng nhập của bản Web chưa đóng cũng dẫn tới trang này (mục 2.4). Ứng dụng "
                 "chưa có trên Microsoft Store, Google Play.", note="2.8: đoạn dẫn")

    # 2.8: tên tệp
    tb = doc.find(f"iThunder-AI-Workspace-{OLD}-Windows-x64-setup.exe", "tbl")
    doc.replace_in(tb, f"iThunder-AI-Workspace-{OLD}-Windows-x64-setup.exe", f"iThunder-AI-Workspace-{VER}-Windows-x64-setup.exe")
    doc.replace_in(tb, f"iThunder-AI-Workspace-{OLD}-Android.apk", f"iThunder-AI-Workspace-{VER}-Android.apk")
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
                 f"và hiển thị màn hình làm việc. Bản {VER} đã thử ngày {DATE} trên bản build cùng mã nguồn với gói phát hành "
                 "(mở như ứng dụng Windows trên trình duyệt Chromium), với AI Gateway giả lập: lần đầu mở chỉ có ô nhập địa "
                 "chỉ AI Gateway; địa chỉ chưa được ghi nhớ khi PassCode còn cần quét khuôn mặt, được ghi nhớ khi PassCode "
                 "trong thời hạn PassTime; mở lại ứng dụng hiện đúng Tổ chức đã nhớ. Chưa chạy chính bộ cài, tệp .apk của gói "
                 f"{VER} trên máy; các phần khác giữ như bản {OLD} (đã thử trên Windows 11 và máy ảo Android 16). Đăng nhập "
                 "bằng tài khoản thật, quét khuôn mặt bằng camera thật, gọi thoại và video trên ứng dụng, điện thoại thật đang "
                 "được kiểm thử thêm. Nếu gặp lỗi, hãy báo Quản trị viên kèm ảnh chụp màn hình và phiên bản ứng dụng.")

    # 2.8: Bước 4 trên Windows, Android
    p = doc.find("Màn hình đăng nhập mở sẵn AI Workspace của AI-TECH Center. Chọn Tổ chức của bạn nếu khác", "p")
    doc.replace_in(p, "Màn hình đăng nhập mở sẵn AI Workspace của AI-TECH Center. Chọn Tổ chức của bạn nếu khác (mục 2.4), rồi "
                      "đăng nhập bằng PassCode.",
                   "Lần đầu mở, nhập địa chỉ AI Gateway của Tổ chức rồi bấm Kết nối (mục 2.4, Ảnh màn hình 6), sau đó đăng "
                   "nhập bằng PassCode.")
    p = doc.find("Màn hình đăng nhập mở sẵn AI Workspace của AI-TECH Center (Ảnh màn hình 7)", "p")
    doc.replace_in(p, "Màn hình đăng nhập mở sẵn AI Workspace của AI-TECH Center (Ảnh màn hình 7); chọn Tổ chức của bạn nếu khác "
                      "(mục 2.4), rồi đăng nhập bằng PassCode.",
                   "Lần đầu mở, nhập địa chỉ AI Gateway của Tổ chức rồi bấm Kết nối (mục 2.4, Ảnh màn hình 7), sau đó đăng "
                   "nhập bằng PassCode.")
    swap_picture(doc, "Ảnh màn hình 6. Ứng dụng AI Workspace 6.11.21 trên Windows 11",
                 os.path.join(SHOTS, "tl1_31_app_windows_login.png"),
                 f"Ứng dụng AI Workspace {VER} trên Windows 11 (bản thử nghiệm), lần đầu mở: ô nhập địa chỉ AI Gateway của "
                 "Tổ chức (AI Gateway giả lập)", 15.0)
    swap_picture(doc, "Ảnh màn hình 7. Ứng dụng AI Workspace 6.11.21 trên Android",
                 os.path.join(SHOTS, "tl1_31_app_android_login.png"),
                 f"Ứng dụng AI Workspace {VER} trên Android (bản thử nghiệm): lần đầu mở (trái) và khi đã ghi nhớ AI Gateway "
                 "của Tổ chức, có nút Nhập địa chỉ AI Gateway khác (phải)", 10.0)

    p = doc.find("và cài đè lên bản đang dùng; Tổ chức đã chọn được giữ nguyên.", "p")
    doc.replace_in(p, "Tổ chức đã chọn được giữ nguyên.", "AI Gateway đã ghi nhớ được giữ nguyên.")

    # 12.1
    faq = doc.table("Ứng dụng trên máy tính, điện thoại có khác bản web không?")
    r = doc.find_row(faq, "Ứng dụng trên máy tính, điện thoại có khác bản web không?")
    doc.set_cell(faq, r, 1,
                 "Cùng giao diện và chức năng. Trên ứng dụng, bạn nhập địa chỉ AI Gateway của Tổ chức ở lần đầu mở; địa chỉ "
                 "được ghi nhớ sau lần đăng nhập thành công đầu tiên. Bản web dùng địa chỉ AI Workspace của Tổ chức (nếu Tổ "
                 "chức chưa đóng bản Web).", note="12.1: ứng dụng và bản web")
    doc.add_row(faq, ["**Ứng dụng không còn ô Chọn Tổ chức?**",
                      f"Từ bản {VER}, ứng dụng không có danh sách Tổ chức sẵn và không tự vào AI Workspace của AI-TECH Center. "
                      "Hỏi Quản trị viên của Tổ chức địa chỉ AI Gateway (hoặc xem trên trang web AI Workspace của Tổ chức), "
                      "nhập vào màn hình đăng nhập rồi bấm Kết nối (mục 2.4)."],
                like=r, after=r, note="12.1: không còn Chọn Tổ chức")

    # 12.2
    t = doc.table("Kiểm tra mạng, bấm Thử lại; hoặc chọn Tổ chức khác, nhập địa chỉ đúng do Quản trị viên cung cấp.")
    r = doc.find_row(t, "Kiểm tra mạng, bấm Thử lại; hoặc chọn Tổ chức khác")
    c = [i for i, cell in enumerate(t.rows[r].cells) if "Kiểm tra mạng, bấm Thử lại" in cell.text][0]
    doc.set_cell(t, r, c, "Kiểm tra mạng, bấm Thử lại; hoặc nhập lại địa chỉ đúng do Quản trị viên cung cấp.",
                 note="12.2: không kết nối được AI Gateway")

    renumber_shots(doc)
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
