# -*- coding: utf-8 -*-
"""TL1 bản 0.37 (11/12/2026): Trợ lý AI lập trình (khóa Trợ lý AI cho OpenCode, Qwen Code, Claude Code).
AI Platform iThunder-AI-OS nhánh agent-gateway-design (PR #17, CHƯA hợp nhất), giao diện ai-workspace nhánh agent-gateway-ui
(CHƯA hợp nhất, chưa có trong ứng dụng phát hành), nên mọi nội dung mới ghi ĐANG PHÁT TRIỂN.
- Trang bìa; "Những điểm mới trong bản 0.37"; bảng "Bạn muốn"; 4.4 (lệnh /agents); mục mới 9.3 (một ảnh màn hình); 12.1;
  Phụ lục C.5.
Ảnh: tl1_23_agents.png, chụp từ AI Workspace nhánh agent-gateway-ui với AI Gateway giả lập (mock_docs.py dùng router
/api/agent thật của agent_gateway, kho khóa trong bộ nhớ, AI Tokens hôm nay giả lập).
Đầu vào: TL1 bản 0.36 ĐÃ điền mục lục. Đầu ra: bản 0.37 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v037.py <TL1_v036.docx> <thư mục ra>"""
import copy
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, clone_heading, insert_picture, new_section, renumber_shots, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE = "11/12/2026"
SHOT = lambda n: os.path.join(HERE, "..", n)  # noqa: E731
LBL = "[[ĐANG PHÁT TRIỂN]]"
CAP = "Ảnh màn hình 9. "     # chú thích mẫu: ảnh Trang Kho Dữ liệu (mục 3.3)


def para_with(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def cell_replace(doc, t, needle, col, old, new):
    r = doc.find_row(t, needle)
    text = doc.text_of(t.cell(r, col)._tc)
    assert old in text, (needle, old)
    doc.set_cell(t, r, col, text.replace(old, new), code=False)


def shot_width(doc, caption_needle):
    pic = doc.find(caption_needle, "p").getprevious()
    return int(next(pic.iter(qn("wp:extent"))).get("cx")) / 360000


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.37, bản dự thảo ngày {DATE} (cập nhật bản 0.36: Trợ lý AI lập trình)")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1,
                 f"Metadata của Kho Dữ liệu (AI Platform nhánh main ngày {DATE}) chưa triển khai;",
                 f"Metadata của Kho Dữ liệu (AI Platform nhánh main ngày {DATE}) chưa triển khai; Trợ lý AI lập trình (mục "
                 "9.3) đang phát triển, chưa có trong ứng dụng phát hành;")

    new_section(doc, "Những điểm mới trong bản 0.36", "Những điểm mới trong bản 0.37",
                f"So với bản 0.36, tài liệu có thêm Trợ lý AI lập trình {LBL}: dành cho người viết phần mềm muốn dùng "
                "OpenCode, Qwen Code, Claude Code với mô hình AI của Tổ chức. Chức năng đang phát triển, chưa có trong ứng "
                "dụng phát hành và chưa Tổ chức nào bật, nên bạn chưa thấy trang này:",
                "So với bản 0.35, trang Kho Dữ liệu có thêm Metadata",
                "Metadata của tệp: xem, thêm, sửa theo mẫu",
                [("Trang Trợ lý AI lập trình (lệnh /agents): tạo, thu hồi khóa Trợ lý AI; hạn mức AI Tokens hôm nay; cấu hình "
                  "mẫu cho Claude Code, OpenCode, phần mềm tương thích OpenAI", "4.4, 9.3"),
                 ("Trợ lý AI lập trình đọc Kho Tri thức, Kho Dữ liệu theo quyền của bạn qua MCP bằng khóa, không cần mã truy "
                  "cập của phiên đăng nhập", "9.2, 9.3"),
                 ("Quản trị viên xem, thu hồi khóa Trợ lý AI của mọi người; kênh Trợ lý AI lập trình ở tab AI Tokens",
                  "Phụ lục C.5")])

    # ---- Bảng "Bạn muốn"
    t = doc.table("Nhắn tin với đồng nghiệp, gọi Trợ lý AI trong nhóm")
    r = doc.find_row(t, "Nhắn tin với đồng nghiệp, gọi Trợ lý AI trong nhóm")
    doc.add_row(t, ["Dùng OpenCode, Qwen Code, Claude Code với mô hình AI của Tổ chức", "Mục 9.3"], like=r, after=r)

    # ---- 4.4
    t = doc.table("Mở trang Tích hợp MCP.")
    r = doc.find_row(t, "Mở trang Tích hợp MCP.")
    doc.add_row(t, ["/agents", f"Mở trang Trợ lý AI lập trình (mục 9.3) {LBL}."], like=r, after=r)

    # ---- 9.2: khóa Trợ lý AI thay cho mã truy cập của phiên
    p = para_with(doc, "Kết nối vào iThunder AI OS: dành cho người dùng công cụ như Claude Desktop hoặc Claude Code")
    doc.para_after(p, p, f"{LBL} Khi Tổ chức đã bật Trợ lý AI lập trình, dùng khóa Trợ lý AI có phạm vi **Kho Tri thức, "
                         "Kho Dữ liệu qua MCP** thay cho mã truy cập của phiên đăng nhập: khóa không hết hạn theo PassTime, "
                         "thu hồi được bất cứ lúc nào (mục 9.3).")

    # ---- 9.3 (trước tiêu đề 10)
    width = shot_width(doc, CAP)
    tpl = para_with(doc, "MCP là chuẩn kết nối giúp AI làm việc với các phần mềm khác.")
    bullet = para_with(doc, "Công cụ AI được dùng trong khung Chat: cho biết AI có thể gọi những công cụ nào")
    step = para_with(doc, "Mở Hồ sơ cá nhân, kéo xuống mục Thiết bị FaceID.")
    anchor = doc.heading("10. Dùng AI theo lĩnh vực công tác").getprevious()
    h = clone_heading(doc, "9.2. Tích hợp MCP (không bắt buộc)", anchor, "9.3. Trợ lý AI lập trình (không bắt buộc)")
    x = doc.para_after(h, tpl,
                       f"{LBL} Trợ lý AI lập trình là phần mềm chạy trên máy tính của bạn, đọc mã nguồn, sửa tệp và chạy "
                       "lệnh theo yêu cầu, như OpenCode, Qwen Code, Claude Code, Cline, Continue, Aider. Thay vì mua gói dịch vụ "
                       "AI riêng, các phần mềm này có thể dùng mô hình AI On-Premise của Tổ chức qua AI Gateway, bằng một "
                       "**khóa Trợ lý AI** do bạn tự tạo. Mã nguồn của bạn được xử lý trên Máy chủ AI của Tổ chức, không gửi ra "
                       "Internet. Đa số người dùng không cần mục này.")
    for m in ["**Điều kiện**: Tổ chức đã bật chức năng này (chưa Tổ chức nào bật) và vai trò của bạn được dùng (mặc định: "
              "Quản trị, Quản trị Đơn vị, Giảng viên, Nhân viên). Gõ lệnh **/agents** để mở trang **Trợ lý AI lập trình**. "
              "Trang báo Tổ chức chưa bật, hoặc vai trò chưa được tạo khóa, nếu chưa đủ điều kiện.",
              "**Hạn mức hôm nay**: số AI Tokens các Trợ lý AI của bạn đã dùng trong ngày so với hạn mức của vai trò (mặc định "
              "1.000.000; Quản trị Đơn vị 2.000.000; Quản trị không giới hạn), giờ làm mới và số lượt đang chạy cùng lúc (mặc "
              "định tối đa 2). Từ 80% hạn mức, thanh chuyển màu cam; hết hạn mức thì Trợ lý AI nhận lỗi 429 tới giờ làm mới."]:
        x = doc.para_after(x, bullet, m)
    x = doc.para_after(x, tpl, "Tạo khóa:")
    for n, m in enumerate([
            "Bấm **Tạo khóa**. Đặt tên theo máy và phần mềm (ví dụ OpenCode laptop) để dễ nhận ra khi cần thu hồi.",
            "Chọn **Hạn dùng** (mặc định 30 ngày, tối đa 90) và **Phạm vi**: **Gọi mô hình** luôn có; **Kho Tri thức, Kho Dữ "
            "liệu qua MCP** cho phép Trợ lý AI đọc Kho theo quyền của bạn; **Mô hình On-Clouds** chỉ hiện khi Tổ chức cho "
            "phép, kèm khuyến cáo mã nguồn sẽ được gửi ra ngoài Tổ chức.",
            "Bấm **Tạo khóa** trong hộp thoại. Khóa (bắt đầu bằng ith_) chỉ hiện **một lần**: bấm **Sao chép** ngay. AI "
            "Gateway không lưu khóa, không hiện lại được.",
            "Ở mục **Cấu hình mẫu**, chọn khung đúng phần mềm của bạn, bấm **+ khóa** để chép cấu hình kèm khóa vừa tạo (nút "
            "chỉ có khi trang còn mở), rồi dán vào máy theo hướng dẫn của phần mềm đó. Chọn mô hình **auto** để AI Gateway "
            "tự chọn mô hình lập trình phù hợp."], start=1):
        x = doc.step_after(x, step, n, m)
    cap = insert_picture(doc, x, SHOT("tl1_23_agents.png"),
                         "Trợ lý AI lập trình: hạn mức hôm nay, các khóa của bạn và cấu hình mẫu (dữ liệu mẫu)", width, CAP)
    x = cap
    for m in ["**Danh sách khóa**: tên, phần đầu của khóa, phạm vi, hạn dùng, lần dùng gần nhất và phần mềm đã dùng khóa. Khóa "
              "hết hạn hoặc đã thu hồi vẫn hiện để bạn đối chiếu. Mỗi người có tối đa 5 khóa còn hiệu lực.",
              "**Thu hồi**: bấm **Thu hồi** ở khóa bị lộ, máy bị mất hoặc không còn dùng. Phần mềm đang dùng khóa đó bị từ chối "
              "ngay. Cần dùng tiếp thì tạo khóa mới.",
              "**Quyền theo vai trò hiện tại**: mỗi lần Trợ lý AI gọi, AI Gateway kiểm tra lại tài khoản của bạn. Tài khoản bị "
              "tạm khóa hoặc thu hồi thì mọi khóa ngưng; vai trò bị hạ thì khóa chỉ còn quyền của vai trò mới."]:
        x = doc.para_after(x, bullet, m)
    gap = copy.deepcopy(blank_para(doc))
    x.addnext(gap)
    doc.note_after(gap, "Lưu ý",
                   "Giữ khóa như PassCode: không gửi cho người khác, không đưa vào mã nguồn hay kho Git, không dán vào trang "
                   "web lạ. Giữ chế độ hỏi quyền của Trợ lý AI trước khi sửa tệp, chạy lệnh; không dùng các tùy chọn bỏ qua "
                   "quyền. Trợ lý AI chạy với quyền của bạn trên máy tính, nên vẫn có thể truy cập mạng, cơ sở dữ liệu hay "
                   "khóa bí mật trên máy dù chỉ mở một thư mục. Kiểm tra lại mã do AI viết trước khi dùng.",
                   blank_template=blank_para(doc))

    # ---- 12.1
    t = doc.table("Tôi không nhận được PassCode?")
    r = doc.find_row(t, "Vì sao ảnh, video trong Kho ghi Lưu trữ, không RAG được?")
    r = doc.add_row(t, ["Gõ /agents nhưng trang báo Tổ chức chưa bật Trợ lý AI lập trình?",
                        "Chức năng đang phát triển; Tổ chức bật khi cập nhật AI Platform. Liên hệ Quản trị viên nếu bạn cần "
                        "(mục 9.3)."], like=r, after=r)
    doc.add_row(t, ["Trợ lý AI lập trình báo lỗi 401 hoặc 429?",
                    "401: khóa sai, hết hạn hoặc đã thu hồi, hãy tạo khóa mới. 429: đã hết hạn mức AI Tokens hôm nay hoặc đang "
                    "chạy quá số lượt cùng lúc; chờ giờ làm mới ghi ở trang /agents (mục 9.3)."], like=r, after=r)

    # ---- Phụ lục C.5
    p = para_with(doc, "Lọc theo nơi chạy, kênh (AI Chat/Work, Trao đổi trực tuyến), người dùng")
    doc.replace_in(p, "kênh (AI Chat/Work, Trao đổi trực tuyến)",
                   "kênh (AI Chat/Work, Trao đổi trực tuyến; Trợ lý AI lập trình khi Tổ chức đã bật)")
    p = para_with(doc, "Tích hợp MCP (lệnh /mcp): đăng ký máy chủ MCP bên ngoài")
    doc.para_after(p, p, f"Trợ lý AI lập trình (lệnh /agents) {LBL}: Quản trị viên thấy thêm mục **Khóa Trợ lý AI của Tổ "
                         "chức**: mọi khóa của mọi người (không hiện khóa, chỉ phần đầu), lọc theo mã người dùng, **Thu hồi** "
                         "khóa của người nghỉ việc hoặc nghi lộ; thao tác được ghi nhật ký. Bật chức năng, vai trò được dùng, "
                         "hạn mức và việc cho phép mô hình On-Clouds do bộ phận kỹ thuật cấu hình (TL2, mục 8.11).")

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
