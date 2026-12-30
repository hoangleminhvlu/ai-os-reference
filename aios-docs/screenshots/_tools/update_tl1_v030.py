# -*- coding: utf-8 -*-
"""TL1 bản 0.30 (08/12/2026): bản Web của AI Workspace đóng lại (ai-workspace PR #32, chưa triển khai).
- Trình duyệt chỉ thấy trang giới thiệu iThunder AI OS, tải TL1, tải Desktop App (khuyến nghị) / Mobile App (để trải nghiệm)
  và địa chỉ AI Gateway của Tổ chức; không đăng nhập được. Kỹ sư vận hành mở lại bản Web theo Tổ chức (WEB_APP_ACCESS).
- Trang bìa; mục "Những điểm mới trong bản 0.30"; 2.1 (hai gạch đầu dòng); 2.4 (đoạn mới + ảnh màn hình); 3.4; 12.1;
  Phụ lục C.
Đầu vào: TL1 bản 0.29 ĐÃ điền mục lục. Đầu ra: bản 0.30 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v030.py <TL1_v029.docx> <thư mục ra>"""
import copy
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import blank_para, insert_picture, new_section, renumber_shots, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
SHOT = os.path.join(os.path.dirname(HERE), "tl1_30_web_portal.png")
DATE, VER = "08/12/2026", "6.12.8"
LBL = "[[ĐANG PHÁT TRIỂN]]"


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.30, bản dự thảo ngày {DATE} (cập nhật bản 0.29: bản Web đóng lại, dùng Desktop App hoặc Mobile App)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 "AI Platform nhánh main ngày 06/12/2026 (đã triển khai tại AI-TECH Center ngày 06/12/2026, có chế độ Tự "
                 f"động); AI Workspace Web nhánh main ngày {DATE} (bản Web đóng lại, chưa triển khai); ứng dụng Windows và "
                 f"Android {VER} (đã gồm Bản Giáo dục, xem TL3)")

    new_section(doc, "Những điểm mới trong bản 0.29", "Những điểm mới trong bản 0.30",
                f"So với bản 0.29, bản Web của AI Workspace đóng lại {LBL} (đã có trong mã nguồn, áp dụng từ khi Tổ chức cập "
                "nhật bản Web); người dùng đăng nhập bằng Desktop App hoặc Mobile App:",
                "So với bản 0.28, ứng dụng Windows, Android 6.12.8",
                "Kết quả thử ứng dụng 6.12.8 trên Windows 11 và Android",
                [("Bản Web chỉ còn trang giới thiệu iThunder AI OS: tải tài liệu TL1, tải ứng dụng, địa chỉ AI Gateway của "
                  "Tổ chức", "2.1, 2.4, 12.1"),
                 ("**Desktop App** (khuyến nghị) và **Mobile App** (để trải nghiệm) là cách đăng nhập AI Workspace",
                  "2.4, 2.8, 3.4"),
                 ("Mở lại bản Web cho một Tổ chức khi cần", "Phụ lục C")])

    # 2.1: thiết bị và địa chỉ
    p = doc.find("Máy tính hoặc điện thoại có trình duyệt web mới (Chrome, Edge, Safari, Firefox)", "p")
    doc.set_para(p,
                 f"Máy tính Windows 11 hoặc điện thoại Android cài ứng dụng AI Workspace (mục 2.8) {LBL}. Bản Web trên "
                 "trình duyệt đang đóng lại: khi Tổ chức đã cập nhật, trình duyệt chỉ còn trang giới thiệu và tải ứng dụng "
                 "(mục 2.4).", note="2.1: thiết bị")
    p = doc.find("Địa chỉ AI Workspace do tổ chức cung cấp, ví dụ https://aiwork.is-tech.vn", "p")
    doc.set_para(p,
                 "Địa chỉ AI Gateway do Quản trị viên của Tổ chức cung cấp: dạng https://<tên miền>.vn qua Internet, hoặc "
                 "http://<địa chỉ IP>:<cổng> trong mạng nội bộ. Ứng dụng tự vào AI Workspace của AI-TECH Center; Tổ chức "
                 "khác chọn trong danh sách hoặc nhập địa chỉ trên màn hình đăng nhập. Mở địa chỉ AI Workspace của Tổ chức "
                 "bằng trình duyệt, bạn thấy trang giới thiệu kèm địa chỉ AI Gateway để nhập trong ứng dụng, hoặc thông báo "
                 "khuyến nghị cài ứng dụng nếu Tổ chức chưa đóng bản Web (mục 2.4).", note="2.1: địa chỉ AI Gateway")

    # 2.4: đoạn mới + ảnh màn hình trước "Thông báo trên bản Web"
    notice = doc.find("Thông báo trên bản Web. Khi mở AI Workspace bằng trình duyệt", "p")
    anchor = notice.getprevious()
    p = doc.para_after(anchor, notice,
                       f"**Bản Web đã đóng** {LBL}. Từ khi Tổ chức cập nhật bản Web mới, mở AI Workspace bằng trình duyệt (ở "
                       "bất kỳ đường dẫn nào) chỉ thấy trang giới thiệu iThunder AI OS, không đăng nhập được. Trang này có: nút "
                       "tải **Desktop App** (Windows 11, khuyến nghị, đầy đủ chức năng) và **Mobile App** (Android, để trải "
                       "nghiệm; sau này một số chức năng chỉ có trên Desktop App); địa chỉ AI Gateway của Tổ chức kèm nút "
                       "**Sao chép**; liên kết tải tài liệu này (TL1, tệp PDF mới nhất trên GitHub), tài liệu TL2, TL3 và Wiki. "
                       "Cài ứng dụng theo mục 2.8, mở ứng dụng, chọn hoặc nhập địa chỉ AI Gateway rồi đăng nhập bằng PassCode "
                       "như trước. iPhone, iPad, máy Mac chưa có ứng dụng.")
    cap = insert_picture(doc, p, SHOT,
                         "Bản Web đã đóng: trang giới thiệu iThunder AI OS, tải ứng dụng, địa chỉ AI Gateway và tài liệu "
                         "(dữ liệu mẫu)", 11.0, "Bản Web: thông báo Nên dùng ứng dụng AI Workspace")
    cap.addnext(copy.deepcopy(blank_para(doc)))
    doc.replace_in(notice, "Thông báo trên bản Web.", "Thông báo trên bản Web chưa đóng.",
                   note="2.4: Thông báo trên bản Web chưa đóng")

    # 3.4: điện thoại
    p = doc.find("AI Workspace dùng được trên trình duyệt điện thoại và trong ứng dụng AI Workspace cho Android", "p")
    doc.set_para(p,
                 f"Trên điện thoại, dùng ứng dụng AI Workspace cho Android (mục 2.8) {LBL} để trải nghiệm; sau này một số "
                 "chức năng sẽ chỉ có trên Desktop App. Bản Web trên trình duyệt điện thoại đóng lại như trên máy tính (mục "
                 "2.4). Hai thanh bên được ẩn để nhường chỗ cho khung trò chuyện. Chạm biểu tượng menu để mở thanh bên, chạm "
                 "vùng nền mờ để đóng. Ứng dụng cho iPhone, iPad là [[ĐỊNH HƯỚNG]].", note="3.4: điện thoại")

    # 12.1
    faq = doc.table("Vì sao bản Web hiện thông báo Nên dùng ứng dụng AI Workspace?")
    r = doc.find_row(faq, "Vì sao bản Web hiện thông báo Nên dùng ứng dụng AI Workspace?")
    doc.set_cell(faq, r, 1,
                 "Bản Web luôn phải kiểm tra người thật khi quét FaceID; ứng dụng Windows, Android an toàn và tiện lợi hơn. "
                 "Ở Tổ chức chưa đóng bản Web, đây là khuyến nghị: bấm Tiếp tục bằng Web App để đăng nhập như bình thường "
                 "(mục 2.4).", note="12.1: thông báo bản Web")
    doc.add_row(faq, ["**Mở AI Workspace bằng trình duyệt chỉ thấy trang giới thiệu, không có ô PassCode?**",
                      "Tổ chức của bạn đã đóng bản Web. Tải Desktop App (khuyến nghị) hoặc Mobile App ngay trên trang đó, cài "
                      "theo mục 2.8, rồi nhập địa chỉ AI Gateway hiện trên trang (nút Sao chép). Chưa có ứng dụng cho iPhone, "
                      "iPad, máy Mac: dùng máy Windows 11 hoặc điện thoại Android, hoặc liên hệ Quản trị viên."],
                like=r, after=r, note="12.1: trang giới thiệu")

    # Phụ lục C
    p = doc.find("Phụ lục này tóm tắt các thao tác trên giao diện. Chi tiết kỹ thuật nằm trong", "p")
    doc.para_after(p, p,
                   f"**Mở lại bản Web cho Tổ chức** {LBL}. Bản Web đóng mặc định. Khi Tổ chức cần dùng bản Web trong một thời "
                   "gian (ví dụ người dùng chưa cài được ứng dụng, hoặc đang mở đăng ký học phần), kỹ sư vận hành ghi "
                   "WEB_APP_ACCESS: true trong cấu hình window.TARA_CONFIG của tệp index.html trên máy chủ Web của Tổ chức; bỏ "
                   "dòng này để đóng lại. Thay đổi chỉ áp dụng cho Tổ chức đó, không ảnh hưởng Desktop App, Mobile App.")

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
