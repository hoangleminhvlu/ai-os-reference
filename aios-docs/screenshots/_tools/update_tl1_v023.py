# -*- coding: utf-8 -*-
"""TL1 bản 0.23 (29/11/2026): cỡ chữ trên ứng dụng Windows, mô hình AI của Trợ lý AI theo hội thoại, mô hình On-Clouds theo vai
trò, ứng dụng 6.11.29 (iThunder-AI-OS PR #10, ai-workspace PR #20, #21).
- Trang bìa; mục "Những điểm mới trong bản 0.23"; 2.8 (6.11.29, Cỡ chữ), 4.3, 8.3 (chụp lại Ảnh màn hình 11), 12.1, 12.2.
Đầu vào: TL1 bản 0.22 ĐÃ điền mục lục. Đầu ra: bản 0.23 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v023.py <TL1_v022.docx> <thư mục ra>"""
import os
import sys

import docx
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import new_section, replace_picture, set_caption, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE, OLD, VER = "29/11/2026", "6.11.23", "6.11.29"
SHOT_COMM = os.path.join(HERE, "..", "tl1_08_comm.png")


def between(doc, start_el, stop_text):
    """Các phần tử từ start_el tới trước tiêu đề stop_text."""
    stop = doc.heading(stop_text)
    out, on = [], False
    for e in doc.elements():
        if e is start_el:
            on = True
        if e is stop:
            break
        if on:
            out.append(e)
    return out


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.23, bản dự thảo ngày {DATE} (cập nhật bản 0.22: cỡ chữ trên ứng dụng Windows, chọn mô hình AI cho Trợ lý AI trong "
                 f"Trao đổi trực tuyến, ứng dụng {VER})")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 f"AI Workspace Web nhánh main ngày {DATE}, ứng dụng Windows và Android {VER}, AI Platform 6.11.18 nhánh main ngày {DATE}")
    new_section(doc, "Những điểm mới trong bản 0.22", "Những điểm mới trong bản 0.23",
                f"So với bản 0.22, ứng dụng {VER} có thêm cỡ chữ trên Windows, và Trợ lý AI trong Trao đổi trực tuyến có mô hình riêng:",
                "So với bản 0.21, bản Web khuyến nghị dùng ứng dụng trước khi đăng nhập:",
                "Thông báo Nên dùng ứng dụng AI Workspace trước trang Đăng nhập",
                [(f"Tải ứng dụng {VER}; cài đè lên bản trước", "2.8"),
                 ("Nút Cỡ chữ trên ứng dụng Windows: chỉ phóng to, thu nhỏ chữ, khung giữ nguyên", "2.8, 12.1"),
                 ("Chọn mô hình AI cho Trợ lý AI (@ai) theo từng hội thoại, dùng chung cho cả nhóm", "8.3"),
                 ("Mô hình On-Clouds dành cho vai trò từ Nhân viên trở lên; trong nhóm, theo vai trò cao nhất", "4.3, 8.3, 12.2")])

    # ---- 2.8: số phiên bản bộ phát hành (ảnh màn hình 6.11.21 giữ nguyên chú thích)
    h = doc.heading("2.8. Cài đặt ứng dụng AI Workspace trên Windows và Android")
    box = doc.find("Bản thử nghiệm đã được kiểm tra cài đặt, gỡ cài đặt", "tbl")
    n = 0
    for e in between(doc, h, "3. Làm quen với màn hình"):
        if e is box:
            continue
        for x in e.iter(qn("w:t")):
            if x.text and OLD in x.text:
                x.text = x.text.replace(OLD, VER)
                n += 1
    assert n >= 6, n
    doc.changes.append(f"2.8: {OLD} -> {VER} ({n} chỗ)")
    doc.set_note(box, "Bản thử nghiệm đã được kiểm tra cài đặt, gỡ cài đặt, cài bản mới đè lên bản cũ, mở ứng dụng, kết nối AI Gateway và "
                      f"hiển thị màn hình làm việc. Bản {VER} đã chạy trên Windows 11 (đăng nhập, Cỡ chữ, Cỡ hiển thị); tệp Android đã kiểm tra "
                      "chữ ký và số phiên bản. Quét khuôn mặt bằng camera thật, gọi thoại và video trên ứng dụng, điện thoại thật đang được kiểm "
                      "thử thêm. Nếu gặp lỗi, hãy báo Quản trị viên kèm ảnh chụp màn hình và phiên bản ứng dụng.")
    # Bước 4 (Windows): giữ hai run đầu "Bước 4" + xuống dòng như step_after, viết lại phần nội dung
    p = doc.find("rồi đăng nhập bằng PassCode. Nút Cỡ hiển thị ở cuối thanh bên trái", "p")
    runs = p.findall(qn("w:r"))
    assert doc.text_of(runs[0]).strip() == "Bước 4", doc.text_of(runs[0])
    base = doc._plain_rpr(p)
    for r in runs[2:]:
        p.remove(r)
    tmp = docx.oxml.OxmlElement("w:p")
    doc._fill(tmp, "Màn hình đăng nhập mở sẵn AI Workspace của AI-TECH Center. Chọn Tổ chức của bạn nếu khác (mục 2.4), rồi đăng nhập "
                   "bằng PassCode. Cuối thanh bên trái (và cuối danh sách hội thoại của Trao đổi trực tuyến) có hai nút: **Cỡ chữ** "
                   "[[ĐANG PHÁT TRIỂN]] chỉ phóng to, thu nhỏ chữ, khung và biểu tượng giữ nguyên, như cỡ chữ trên điện thoại (Ctrl Shift + / "
                   "Ctrl Shift - / Ctrl Shift 0); **Cỡ hiển thị** phóng to, thu nhỏ cả màn hình (Ctrl + / Ctrl - / Ctrl 0). Bấm vào số phần "
                   "trăm để về 100%. Mức đã chọn được ghi nhớ trên máy.", base)
    for r in tmp.findall(qn("w:r")):
        p.append(r)
    doc.changes.append("2.8 Bước 4: Cỡ chữ, Cỡ hiển thị")

    # ---- 4.3
    p = doc.find("Hai loại mô hình trả lời khác nhau khi Kho chưa có thông tin", "p")
    doc.para_after(p, p, "**Mô hình theo vai trò** [[ĐANG PHÁT TRIỂN]]. Khi AI Gateway của Tổ chức đã cập nhật, mô hình On-Clouds (tốn phí "
                         "dịch vụ của Tổ chức) chỉ có trong danh sách của Quản trị viên, Quản trị Đơn vị, Giảng viên và Nhân viên; mô hình "
                         "On-Premises thì mọi vai trò đều dùng được. Tổ chức có thể đổi danh sách vai trò này. Mô hình chọn ở đây chỉ áp dụng "
                         "cho khung AI Chat/Work của bạn; Trợ lý AI trong Trao đổi trực tuyến có lựa chọn riêng (mục 8.3).")

    # ---- 8.3
    p = doc.find("Câu hỏi nối tiếp ngắn được hiểu theo câu hỏi @ai liền trước.", "p")
    q = doc.para_after(p, p, "**Chọn mô hình AI cho Trợ lý AI** [[ĐANG PHÁT TRIỂN]]: dùng ô **Trợ lý AI dùng** ngay dưới ô soạn tin (Ảnh màn "
                             "hình 11). Mô hình được chọn riêng cho từng hội thoại và dùng chung cho cả nhóm; thành viên nào cũng đổi được, mọi "
                             "người thấy ngay. Lựa chọn này không ảnh hưởng mô hình bạn đang chọn ở khung AI Chat/Work, và ngược lại. Để "
                             "**Mặc định** thì Trợ lý AI dùng mô hình mặc định của Tổ chức.")
    doc.para_after(q, p, "Danh sách mô hình theo **vai trò cao nhất** trong các thành viên của hội thoại: mô hình On-Clouds chỉ có khi trong "
                         "nhóm có Quản trị viên, Quản trị Đơn vị, Giảng viên hoặc Nhân viên. Bên cạnh ô chọn ghi vai trò đó; rê chuột lên ô "
                         "để xem giải thích. Nếu người có vai trò cao rời nhóm, Trợ lý AI báo không dùng được mô hình đang chọn: hãy chọn mô "
                         "hình khác. Ô này chỉ có khi AI Gateway của Tổ chức đã cập nhật; trước đó, Trợ lý AI dùng mô hình bạn đang chọn ở "
                         "AI Chat/Work.")
    cap = replace_picture(doc, "Gọi @ai trong hội thoại nhóm: câu hỏi có nút Sao chép", SHOT_COMM)
    set_caption(doc, cap, "Gọi @ai trong hội thoại nhóm: câu hỏi có nút Sao chép; Trợ lý AI chào từng thành viên, trích nguồn, ghi mô hình, "
                          "thời gian, số token, kèm Sao chép và Lưu DOCX; ô Trợ lý AI dùng dưới ô soạn tin (dữ liệu mẫu)")

    # ---- 12.1
    t = doc.table("Vì sao bản Web hiện thông báo Nên dùng ứng dụng AI Workspace?")
    r = doc.find_row(t, "Bấm nút tải ứng dụng nhưng không mở được trang GitHub?")
    for row in [["**Chữ trên ứng dụng Windows quá nhỏ hoặc quá lớn?**",
                 "Dùng nút **Cỡ chữ** ở cuối thanh bên trái (Ctrl Shift + / Ctrl Shift -) để đổi riêng cỡ chữ, hoặc **Cỡ hiển thị** "
                 "(Ctrl + / Ctrl -) để phóng to cả màn hình; bấm vào số phần trăm để về 100% (mục 2.8). Trên Android, đổi cỡ chữ trong Cài đặt "
                 "của điện thoại; trên trình duyệt, dùng chức năng phóng to của trình duyệt."],
                ["**Vì sao tôi không thấy mô hình On-Clouds?**",
                 "Từ khi AI Gateway của Tổ chức cập nhật, mô hình On-Clouds chỉ dành cho vai trò từ Nhân viên trở lên (mục 4.3). Trong Trao "
                 "đổi trực tuyến, danh sách theo vai trò cao nhất của nhóm (mục 8.3)."],
                ["**Đổi mô hình cho @ai có làm đổi mô hình ở AI Chat/Work không?**",
                 "Không. Mỗi hội thoại trong Trao đổi trực tuyến có mô hình riêng, dùng chung cho cả nhóm (mục 8.3)."]]:
        r = doc.add_row(t, row, like=r, after=r)

    # ---- 12.2
    t = doc.table("Tổ chức chưa cấu hình khóa API")
    r = doc.find_row(t, "Tổ chức chưa cấu hình khóa API")
    doc.add_row(t, ["Vai trò … không được dùng mô hình On-Clouds …",
                    "Vai trò của bạn (hoặc vai trò cao nhất trong hội thoại, với Trợ lý AI) không được dùng mô hình On-Clouds đã chọn.",
                    "Chọn mô hình On-Premises (ở Trao đổi trực tuyến: ô Trợ lý AI dùng); liên hệ Quản trị viên nếu công việc cần mô hình này."],
                like=r, after=r)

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
