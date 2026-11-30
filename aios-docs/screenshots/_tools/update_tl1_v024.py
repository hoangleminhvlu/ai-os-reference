# -*- coding: utf-8 -*-
"""TL1 bản 0.24 (30/11/2026): khung mã nguồn trong câu trả lời (ai-workspace PR #23), Lịch sử Làm việc đúng thứ tự
(iThunder-AI-OS PR #11), Kết thúc nhóm, Xuất DOCX, Lưu trữ nhóm (iThunder-AI-OS PR #12, ai-workspace PR #22).
- Trang bìa; mục "Những điểm mới trong bản 0.24"; 4.7 (ảnh mới tl1_16_code_block.png), 7, 8.4, C.6 mới (ảnh mới
  tl1_17_comm_archive.png), 12.1.
Đầu vào: TL1 bản 0.23 ĐÃ điền mục lục. Đầu ra: bản 0.24 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v024.py <TL1_v023.docx> <thư mục ra>"""
import copy
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import blank_para, clone_heading, insert_picture, new_section, renumber_shots, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE, VER = "30/11/2026", "6.11.29"
SHOT_CODE = os.path.join(HERE, "..", "tl1_16_code_block.png")
SHOT_ARCHIVE = os.path.join(HERE, "..", "tl1_17_comm_archive.png")


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.24, bản dự thảo ngày {DATE} (cập nhật bản 0.23: khung mã nguồn trong câu trả lời, Lịch sử Làm việc đúng thứ tự, "
                 "Kết thúc nhóm, Xuất DOCX, Lưu trữ nhóm)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 f"AI Workspace Web nhánh main ngày {DATE}, ứng dụng Windows và Android {VER}, AI Platform 6.11.18 nhánh main ngày {DATE}")
    new_section(doc, "Những điểm mới trong bản 0.23", "Những điểm mới trong bản 0.24",
                "So với bản 0.23, câu trả lời có khung mã nguồn, Lịch sử Làm việc hiển thị đúng thứ tự, và nhóm trao đổi có thể kết "
                "thúc, xuất ra Word:",
                f"So với bản 0.22, ứng dụng {VER} có thêm cỡ chữ trên Windows",
                f"Tải ứng dụng {VER}; cài đè lên bản trước",
                [("Khung mã nguồn trong câu trả lời: Sao chép, Tải về, CSV xem dạng bảng, tô màu cú pháp", "4.7"),
                 ("Lịch sử Làm việc: câu hỏi và câu trả lời xen kẽ đúng thứ tự", "7"),
                 ("Xuất lịch sử hội thoại ra DOCX; Kết thúc nhóm (người quản lý nhóm)", "8.4"),
                 ("Lưu trữ nhóm đã kết thúc: chỉ Quản trị viên xem, chỉ đọc, nguyên trạng", "C.6, 12.1")])

    # ---- 4.7 Khung mã nguồn
    tpl = doc.find("Các nút này giống nhau ở khung AI Chat/Work và Trao đổi trực tuyến", "p")
    p = doc.para_after(tpl, tpl, "**Khung mã nguồn** [[ĐANG PHÁT TRIỂN]]: đoạn mã (Python, SQL, JSON, Shell…) và dữ liệu như CSV trong câu "
                                 "trả lời hiện trong một khung riêng, ghi tên ngôn ngữ và số dòng, tô màu cú pháp, có số dòng. Các nút trên "
                                 "khung: **Sao chép** (chép đúng nội dung gốc, không kèm số dòng), **Tải về** (lưu thành tệp đúng đuôi, "
                                 "vd. .py, .csv; tệp CSV mở bằng Excel vẫn đúng tiếng Việt), **Xuống dòng** cho dòng dài. Dữ liệu CSV "
                                 "được hiện dạng **Bảng**, bấm **Văn bản** để xem nguyên văn. Khung dài được thu gọn, bấm **Xem toàn bộ** "
                                 "để mở hết. Khung có ở AI Chat/Work, @ai trong Trao đổi trực tuyến và Lịch sử Làm việc.")
    insert_picture(doc, p, SHOT_CODE, "Câu trả lời có khung mã nguồn: Python tô màu, có số dòng; CSV xem dạng bảng; mỗi khung có Sao "
                                      "chép, Tải về (dữ liệu mẫu)", 16.0, "Lịch sử Làm việc: danh sách phiên và nội dung phiên đang chọn")

    # ---- 7. Lịch sử Làm việc
    cap = doc.find("Lịch sử Làm việc: danh sách phiên và nội dung phiên đang chọn", "p")
    doc.para_after(cap, "Bấm Lịch sử Làm việc ở thanh bên trái để xem các phiên trò chuyện",
                   "Nội dung một phiên hiển thị theo đúng thứ tự trao đổi: Câu hỏi 1, Câu trả lời 1, Câu hỏi 2, Câu trả lời 2… "
                   "[[ĐANG PHÁT TRIỂN]]. Trên AI Platform chưa cập nhật, phiên có thể hiện hết các câu hỏi rồi mới tới các câu trả "
                   "lời. Với phiên lưu trước ngày 30/11/2026, giờ của câu hỏi có thể sớm hơn thực tế 7 giờ cho tới khi Quản trị viên "
                   "chạy công cụ sửa giờ; nội dung không bị ảnh hưởng.")

    # ---- 8.4 Quản lý hội thoại
    p = doc.find("Bấm biểu tượng thành viên ở đầu hội thoại để xem người tham gia", "p")
    doc.set_para(p, "Bấm biểu tượng thành viên ở đầu hội thoại để xem người tham gia, đổi tên, chọn Kho Tri thức cho @ai, thêm "
                    "hoặc mời bớt thành viên (nếu bạn quản lý nhóm), **Xuất DOCX**, **Kết thúc nhóm** hoặc **Rời hội thoại**.")
    q = doc.para_after(p, p, "**Xuất DOCX** [[ĐANG PHÁT TRIỂN]]: mọi thành viên tải lịch sử trao đổi về thành tệp Word, gồm thông tin "
                             "hội thoại, danh sách thành viên và toàn bộ tin nhắn theo ngày, đúng như bạn thấy trên màn hình (tin đã xóa "
                             "chỉ ghi \"Tin nhắn đã bị xóa\").")
    q = doc.para_after(q, p, "**Kết thúc nhóm** [[ĐANG PHÁT TRIỂN]]: chỉ người quản lý nhóm thấy nút này. Sau khi xác nhận, nhóm biến khỏi "
                             "danh sách của mọi thành viên (kể cả bạn); không ai gửi, sửa, xóa tin nhắn hay gọi @ai được nữa, và không mở "
                             "lại được. Toàn bộ lịch sử được lưu nguyên trạng trong cơ sở dữ liệu của Tổ chức; chỉ Quản trị viên Tổ chức "
                             "xem lại được (Phụ lục C.6).")
    blank = blank_para(doc)
    doc.note_after(q, "Lưu ý", "Nếu cần giữ lịch sử nhóm, hãy bấm Xuất DOCX trước khi kết thúc nhóm. Tin nhắn bạn xóa chỉ ẩn trên màn "
                               "hình; nội dung gốc và các bản trước khi sửa vẫn được lưu để Quản trị viên tra soát khi cần.",
                   blank_template=blank)

    # ---- C.6 Lưu trữ nhóm
    mcp = doc.find("Tích hợp MCP (lệnh /mcp): đăng ký máy chủ MCP bên ngoài", "p")
    h = clone_heading(doc, "C.5. Giám sát Hệ thống và Tích hợp MCP", mcp, "C.6. Lưu trữ nhóm")
    intro = doc.para_after(h, "Phụ lục này tóm tắt các thao tác trên giao diện",
                           "Nhóm Trao đổi trực tuyến đã kết thúc (mục 8.4) không còn hiện với thành viên. Quản trị viên Tổ chức "
                           "(admin) xem lại ở trang **Lưu trữ nhóm** [[ĐANG PHÁT TRIỂN]]: mở Trao đổi trực tuyến, bấm **Lưu trữ nhóm** "
                           "ở đầu trang (chỉ hiện với Quản trị viên).")
    b = doc.para_after(intro, mcp, "Danh sách nhóm đã kết thúc (tìm theo tên hoặc mã), kèm thời điểm kết thúc, số người, số tin.")
    b = doc.para_after(b, mcp, "Nội dung **nguyên trạng, chỉ đọc**: người từng tham gia kèm giờ vào, rời nhóm; nội dung gốc của tin đã bị "
                               "xóa (khung đỏ); các bản trước khi sửa (bấm Xem bản trước khi sửa); tải tệp đính kèm. Không có nút gửi, "
                               "sửa hay xóa.")
    b = doc.para_after(b, mcp, "**Xuất DOCX**: tệp Word nguyên trạng, gồm cả tin đã xóa và bản trước khi sửa, để lưu hồ sơ hoặc tra soát.")
    b = doc.para_after(b, mcp, "Mỗi lần xem, xuất hay tải tệp đều được ghi nhật ký kiểm toán. Vai trò khác (kể cả Quản trị Đơn vị) không mở "
                               "được trang này.")
    insert_picture(doc, b, SHOT_ARCHIVE, "Lưu trữ nhóm (Quản trị viên): nhóm đã kết thúc, tin đã sửa kèm bản trước, tin đã xóa hiện nội "
                                         "dung gốc, chỉ đọc (dữ liệu mẫu)", 16.0, "Giám sát Hệ thống, tab AI Tokens")

    # ---- 12.1
    t = doc.table("Vì sao bản Web hiện thông báo Nên dùng ứng dụng AI Workspace?")
    r = doc.find_row(t, "Đổi mô hình cho @ai có làm đổi mô hình ở AI Chat/Work không?")
    for row in [["**Sao chép một đoạn mã hay bảng CSV trong câu trả lời thế nào?**",
                 "Dùng nút **Sao chép** hoặc **Tải về** trên chính khung mã nguồn (mục 4.7); nút Sao chép dưới câu trả lời chép cả câu trả lời."],
                ["**Lịch sử Làm việc hiện hết câu hỏi rồi mới tới câu trả lời?**",
                 "AI Platform của Tổ chức chưa cập nhật. Sau khi cập nhật, các phiên (kể cả phiên cũ) hiện xen kẽ đúng thứ tự (mục 7)."],
                ["**Nhóm đã kết thúc thì ai xem lại được?**",
                 "Chỉ Quản trị viên Tổ chức, ở trang Lưu trữ nhóm, chỉ đọc (Phụ lục C.6). Thành viên nên Xuất DOCX trước khi nhóm kết thúc."]]:
        r = doc.add_row(t, row, like=r, after=r)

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
