# -*- coding: utf-8 -*-
"""TL2 bản 0.25 (30/11/2026): Lịch sử Làm việc đúng thứ tự và script sửa giờ câu hỏi cũ (iThunder-AI-OS PR #11), Kết thúc
nhóm, Xuất DOCX, Lưu trữ nhóm (iThunder-AI-OS PR #12, ai-workspace PR #22), khung mã nguồn (ai-workspace PR #23).
- Trang bìa; mục "Những điểm mới trong bản 0.25"; 5.5, 8.6 (ảnh mới tl1_17_comm_archive.png), 8.8, 9.4, 10.1, 11.3,
  Phụ lục A, B, G.
Đầu vào: TL2 bản 0.24 ĐÃ điền mục lục. Đầu ra: bản 0.25 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v025.py <TL2_v024.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import blank_para, insert_picture, new_section, renumber_shots, unfill_toc  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
DATE, VER = "30/11/2026", "6.11.29"
SHOT_ARCHIVE = os.path.join(HERE, "..", "tl1_17_comm_archive.png")


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.25, bản dự thảo ngày {DATE} (cập nhật bản 0.24: Lịch sử Làm việc đúng thứ tự và script sửa giờ, Kết thúc nhóm, "
                 "Xuất DOCX, Lưu trữ nhóm, khung mã nguồn)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 f"AI Workspace {VER} và AI Platform 6.11.18 (nhánh main ngày {DATE}, sau khi hợp nhất PR #5 đến #12 của iThunder-AI-OS và "
                 "PR #6 đến #23 của ai-workspace)")
    new_section(doc, "Những điểm mới trong bản 0.24", "Những điểm mới trong bản 0.25",
                "Bổ sung sửa lỗi thứ tự Lịch sử Làm việc (iThunder-AI-OS PR #11), Kết thúc nhóm và Lưu trữ nhóm (iThunder-AI-OS PR #12, "
                "ai-workspace PR #22), khung mã nguồn (ai-workspace PR #23). Các thay đổi và nơi mô tả:",
                "Bổ sung quy tắc mô hình theo vai trò, mô hình của Trợ lý AI theo hội thoại",
                "Mô hình On-Clouds theo vai trò (AI_ONCLOUDS_ROLES)",
                [("Lịch sử Làm việc sắp theo thứ tự ghi; script sửa giờ câu hỏi cũ, cách chạy trên từng máy chủ", "8.8, 9.4, 11.3"),
                 ("Kết thúc nhóm, lưu nguyên trạng (bản trước khi sửa), Xuất DOCX, Lưu trữ nhóm chỉ admin", "5.5, 8.6, 10.1, A.4, B"),
                 ("Khung mã nguồn trong câu trả lời (giao diện, highlight.js)", "8.8"),
                 ("Thứ tự triển khai, xử lý sự cố", "9.4, 11.3")])

    # ---- 5.5 COMM_ARCHIVE_ROLES
    t = doc.table("COMM_ROLES, COMM_GROUP_ROLES")
    r = doc.find_row(t, "COMM_ROLES, COMM_GROUP_ROLES")
    doc.add_row(t, ["COMM_ARCHIVE_ROLES", "Vai trò xem Lưu trữ nhóm đã kết thúc (mặc định admin), chỉ đọc"], like=r, after=r)

    # ---- 8.6 Kết thúc nhóm, Lưu trữ nhóm
    p = doc.find("lưu theo hội thoại (metadata.model, metadata.runtime)", "p")
    q = doc.para_after(p, p, "**Kết thúc nhóm, Lưu trữ nhóm** [[ĐANG PHÁT TRIỂN]] (iThunder-AI-OS PR #12, ai-workspace PR #22). Người quản "
                             "lý nhóm gọi POST /api/comm/conversations/{id}/end (chỉ hội thoại nhóm): ghi ended_at, ended_by và một tin hệ "
                             "thống; từ đó mọi API của thành viên trên hội thoại trả 410 và nhóm không còn trong danh sách. Không có API xóa "
                             "hội thoại hay xóa hẳn tin nhắn: xóa tin vẫn là xóa mềm (deleted_at), sửa tin lưu nội dung cũ vào "
                             "iAIP_comm_message_versions trong cùng giao dịch.")
    q = doc.para_after(q, p, "Thành viên xuất DOCX hội thoại đang hoạt động qua GET /api/comm/conversations/{id}/export (như trên giao diện). "
                             "Vai trò trong COMM_ARCHIVE_ROLES (admin) xem nhóm đã kết thúc qua /api/comm/archive, /archive/{id} (nguyên "
                             "trạng: nội dung tin đã xóa, bản trước khi sửa, người từng tham gia kèm joined_at, left_at), /archive/{id}/export "
                             "(DOCX nguyên trạng, comm_gateway/transcript.py), /archive/{id}/attachments/{att}; chỉ đọc, mỗi lần gọi ghi nhật "
                             "ký comm.archive.view, comm.archive.export, comm.archive.attachment. Giao diện: trang /comm/archive.")
    insert_picture(doc, q, SHOT_ARCHIVE, "Lưu trữ nhóm (admin): nhóm đã kết thúc, chỉ đọc; tin đã sửa kèm bản trước, tin đã xóa hiện nội "
                                         "dung gốc (dữ liệu mẫu)", 16.0, "Trợ lý AI trả lời @ai trong hội thoại nhóm, kèm mô hình")

    # ---- 8.8 Lịch sử, khung mã nguồn
    box = doc.find("Thông tin end được lưu vào cột metadata (JSONB) của iAIP_chat_messages", "tbl")
    doc.replace_in(box, "CHAT_HISTORY_ROLES được lưu lịch sử AI Chat/Work.",
                   "CHAT_HISTORY_ROLES được lưu lịch sử AI Chat/Work. Từ iThunder-AI-OS PR #11, /api/chat/history, MCP get_history và "
                   "ngữ cảnh câu hỏi nối tiếp sắp theo id (thứ tự ghi); câu hỏi và updated_at của phiên dùng CURRENT_TIMESTAMP như câu "
                   "trả lời. Trước đó câu hỏi ghi bằng giờ UTC nên lịch sử hiện hết câu hỏi rồi mới tới câu trả lời; giờ của dữ liệu cũ "
                   "sửa bằng scripts/fix_chat_prompt_time.py (mục 9.4).")
    doc.para_after(box, "Theo nguyên tắc truy vết của TARA, mỗi câu trả lời ở AI Chat/Work",
                   "Giao diện hiển thị khối mã trong câu trả lời bằng khung mã nguồn [[ĐANG PHÁT TRIỂN]] (ai-workspace PR #23, "
                   "src/components/CodeBlock.jsx): tô màu cú pháp bằng highlight.js (khoảng 20 ngôn ngữ), Sao chép nội dung gốc, Tải "
                   "về thành tệp (CSV kèm BOM UTF-8), CSV / TSV xem dạng bảng. Chỉ là phần hiển thị: nội dung lưu và Lưu DOCX "
                   "(doc_export, khối mã chữ Consolas) không đổi.")

    # ---- 9.4 Nâng cấp
    box = doc.find("Nâng cấp lên bản ngày 17/11/2026: chạy scripts/init_database.sh", "tbl")
    blank = blank_para(doc)
    doc.note_after(box, "Lưu ý", "Nâng cấp lên bản ngày 30/11/2026: AI Platform tự thêm cột ended_at, ended_by và bảng "
                                 "iAIP_comm_message_versions ở lần khởi động đầu. Triển khai AI Platform và bản Web cùng lúc. Sau khi triển khai, "
                                 "trên từng máy chủ chạy scripts/fix_chat_prompt_time.py để sửa giờ câu hỏi cũ của Lịch sử Làm việc: chạy thử "
                                 "(mặc định, chỉ báo cáo), xem số câu hỏi và độ lệch (7 giờ), rồi chạy với --apply (một giao dịch, sao lưu mã "
                                 "và giờ ra backups/, nhật ký bảng iAIP_chat_time_fix); --rollback trả lại như cũ. Hướng dẫn: "
                                 "scripts/HUONG_DAN_SUA_GIO_LICH_SU.md.", blank_template=blank)

    # ---- 10.1
    p = doc.find("Trợ lý AI trong nhóm chỉ dùng giao quyền của mọi thành viên", "p")
    doc.para_after(p, p, "Lịch sử Trao đổi trực tuyến lưu nguyên trạng: không có API xóa hội thoại hay xóa hẳn tin nhắn, sửa tin giữ "
                         "bản cũ; nhóm đã kết thúc chỉ COMM_ARCHIVE_ROLES (admin) xem, chỉ đọc, có nhật ký từng lần xem / xuất (mục 8.6).")

    # ---- 11.3
    t = doc.table("Không có mô hình trong danh sách")
    r = doc.find_row(t, "Ứng dụng 6.11.29 không có ô Trợ lý AI dùng")
    for row in [["Lịch sử Làm việc hiện hết câu hỏi rồi mới tới câu trả lời", "AI Platform chưa có iThunder-AI-OS PR #11",
                 "Cập nhật AI Platform; phiên cũ hiện đúng ngay, giờ câu hỏi cũ sửa bằng scripts/fix_chat_prompt_time.py (mục 9.4)"],
                ["Script sửa giờ báo câu hỏi \"không xác định được\"", "Câu trả lời đến sau câu hỏi quá 1 giờ hoặc không khớp độ lệch",
                 "Giữ nguyên (không sửa); kiểm tra tay nếu cần. --skip-unpaired bỏ qua câu hỏi không có câu trả lời"],
                ["Thành viên mở nhóm báo 410, nhóm biến mất", "Người quản lý nhóm đã kết thúc nhóm",
                 "Dữ liệu còn nguyên; admin xem ở Lưu trữ nhóm (mục 8.6)"],
                ["Không thấy nút Lưu trữ nhóm", "Vai trò không thuộc COMM_ARCHIVE_ROLES, hoặc AI Platform chưa có PR #12",
                 "Đăng nhập bằng tài khoản admin; cập nhật AI Platform và bản Web"]]:
        r = doc.add_row(t, row, like=r, after=r)

    # ---- Phụ lục A
    t = doc.table("GET /api/chat/history, DELETE")
    r = doc.find_row(t, "GET /api/chat/history, DELETE")
    doc.set_cell(t, r, 1, "Xem (kèm metadata của câu trả lời, theo thứ tự ghi), xóa một phiên", code=False)
    t = doc.table("GET /api/models")
    r = doc.find_row(t, "/api/comm/*, WS /ws/comm")
    doc.set_cell(t, r, 1, "Hội thoại, tin nhắn, thành viên, tệp, tìm người, gọi thoại / video; kênh thời gian thực (ai_start, ai_meta, "
                          "ai_delta, ai_done). PATCH /api/comm/conversations/{id} nhận model, runtime của Trợ lý AI (mọi thành viên); "
                          "POST …/{id}/end kết thúc nhóm; GET …/{id}/export xuất DOCX; /api/comm/archive… Lưu trữ nhóm (admin, chỉ đọc)",
                 code=False)

    # ---- Phụ lục B
    t = doc.table("iAIP_comm_conversations, iAIP_comm_members,")
    r = doc.find_row(t, "iAIP_comm_conversations, iAIP_comm_members,")
    doc.set_cell(t, r, 1, "Trao đổi trực tuyến; ended_at, ended_by: nhóm đã kết thúc", code=False)
    r = doc.add_row(t, ["iAIP_comm_message_versions", "Nội dung tin nhắn trước mỗi lần sửa (Lưu trữ nhóm)", "mã nguồn"], like=r, after=r)
    doc.add_row(t, ["iAIP_chat_time_fix", "Giờ cũ / giờ mới của bản ghi đã sửa bằng scripts/fix_chat_prompt_time.py (để --rollback)",
                    "script"], like=r, after=r)

    # ---- Phụ lục G
    t = doc.table("Căn cứ chính của nội dung hiện trạng")
    r = doc.find_row(t, "Căn cứ chính của nội dung hiện trạng")
    old = t.cell(r, 0).text
    new = old.replace("nhánh main ngày 29/11/2026", f"nhánh main ngày {DATE}").replace(
        f"AI Workspace {VER} (PR #21)",
        f"AI Workspace {VER} (PR #21), Lịch sử Làm việc đúng thứ tự (iThunder-AI-OS PR #11), Kết thúc nhóm và Lưu trữ nhóm "
        "(iThunder-AI-OS PR #12, ai-workspace PR #22), khung mã nguồn (ai-workspace PR #23)")
    assert DATE in new and "PR #23" in new, new
    doc.set_cell(t, r, 0, new, code=False)

    renumber_shots(doc)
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
