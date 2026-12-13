# -*- coding: utf-8 -*-
"""TL3 bản 0.13 (13/12/2026): Trợ lý AI lập trình trong Bản Giáo dục; tách kho Bản Giáo dục.
Ngày 13/12/2026, bản 6.12.11 đóng băng (tag v6.12.11); Bản Giáo dục có kho mã nguồn riêng tách từ 6.12.11 (AI Platform
iThunder-AI-OS-EDU main cfa25e2, AI Workspace ai-workspace-edu main cb8452c, cả hai Private) và ứng dụng riêng iThunder AI
Workspace EDU (chưa phát hành, trang phát hành Public ai-workspace-edu-releases). Trợ lý AI lập trình (agent_gateway/, trang
/agents) đã hợp nhất vào main của hai kho EDU, có gói triển khai nhưng chưa triển khai ở Tổ chức nào, tắt mặc định, nên ghi
ĐANG PHÁT TRIỂN.
- Trang bìa (Phiên bản tài liệu, Phiên bản phần mềm đối chiếu); "Đọc trước khi bắt đầu"; hai hộp Lưu ý chương 1; 5.1;
  chương mới 6 (6.1 đến 6.4, một ảnh màn hình).
Ảnh: tl3_14_agents.png, chụp bằng shots_edu.cjs (job tl3_14_agents, giảng viên mẫu) từ ai-workspace-edu main với
mock_edu.py chạy trên mã ~/ai-platform-edu (router /api/agent THẬT, kho khóa trong bộ nhớ, dữ liệu mẫu).
Đầu vào: TL3 bản 0.12 ĐÃ điền mục lục. Đầu ra: bản 0.13 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v013.py <TL3_v012.docx> <thư mục ra>"""
import copy
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, clone_heading, insert_picture, renumber_shots, unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE = "13/12/2026"
SHOT = lambda n: os.path.join(HERE, "..", n)  # noqa: E731
DEV, HAS = "[[ĐANG PHÁT TRIỂN]]", "[[ĐÃ CÓ]]"
REL = "https://github.com/hoangleminhvlu/ai-workspace-edu-releases"
CAP = "Ảnh màn hình 13. "     # chú thích mẫu: Quản trị đào tạo (mục 4.4)


def para_with(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def shot_width(doc, caption_needle):
    pic = doc.find(caption_needle, "p").getprevious()
    return int(next(pic.iter(qn("wp:extent"))).get("cx")) / 360000


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.13, bản dự thảo ngày {DATE} (cập nhật bản 0.12: Trợ lý AI lập trình; Bản Giáo dục có kho mã nguồn và "
                 "ứng dụng riêng)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 f"Từ {DATE}: AI Platform và AI Workspace Bản Giáo dục, kho mã nguồn riêng tách từ bản 6.12.11 (AI Platform "
                 "cfa25e2, AI Workspace cb8452c; đã gồm Trợ lý AI lập trình, chương 6), EDITION=edu mặc định. Chương 1 đến 5 "
                 "đối chiếu bản 6.12.9 / 6.12.11 (iThunder-AI-OS c6a5060, ai-workspace 7e112c6), không đổi khi tách kho. Tại "
                 "Khoa Công nghệ Thông tin (VLU-CNTT, https://ai-tech.vlu.edu.vn): AI Platform triển khai ngày 07/12/2026 "
                 "(52eabe7, mã chạy giống c6a5060), bản Web cập nhật ngày 09/12/2026; gói triển khai Bản Giáo dục ngày "
                 f"{DATE} chưa chạy. AI-TECH Center và các Tổ chức khác chạy Bản Doanh nghiệp 6.12.x. Ứng dụng Windows, "
                 "Android, Linux 6.12.11 dùng được với Bản Giáo dục; ứng dụng iThunder AI Workspace EDU chưa phát hành; ứng "
                 "dụng iOS, iPadOS, macOS đang build thử", code=False)

    p = para_with(doc, "DevOps Lab và chuyển đổi từ AI-LMS")   # phụ đề trang bìa
    doc.replace_in(p, "DevOps Lab và chuyển đổi từ AI-LMS", "DevOps Lab, Trợ lý AI lập trình và chuyển đổi từ AI-LMS")

    p = para_with(doc, "Tài liệu dành cho sinh viên, giảng viên, người quản lý đào tạo và kỹ sư vận hành Bản Giáo dục")
    doc.replace_in(p, "chương 5 cho kỹ sư cài đặt và chuyển đổi từ AI-LMS.",
                   "chương 5 cho kỹ sư cài đặt và chuyển đổi từ AI-LMS; chương 6 về Trợ lý AI lập trình cho giảng viên, "
                   "sinh viên ngành Công nghệ Thông tin và kỹ sư vận hành.")

    box = doc.find("Từ ngày 07/12/2026, Bản Giáo dục chạy dùng thử tại AI Gateway", "tbl")
    doc.set_note(box, "Từ ngày 07/12/2026, Bản Giáo dục chạy dùng thử tại AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, "
                      f"https://ai-tech.vlu.edu.vn) để người dùng đánh giá, nên các chức năng ở chương 1 đến 4 mang nhãn {HAS}. "
                      "Từ ngày 08/12/2026, một mã nguồn và một ứng dụng AI Workspace cho mọi Tổ chức, chỉ khác biến EDITION. "
                      "Ngày 09/12/2026, mọi Tổ chức cập nhật lên bản 6.12.9: ứng dụng nhập địa chỉ AI Gateway, bản Web đóng mặc "
                      f"định (mục 1.1, 1.4). Từ ngày {DATE}, Bản Giáo dục có kho mã nguồn và ứng dụng AI Workspace EDU riêng, "
                      "tách từ bản 6.12.11 (mục 5.1); góp ý trong thời gian đánh giá vẫn có thể làm thay đổi giao diện. DevOps "
                      "Lab (mục 2.7, 3.7, 5.3), chuyển đổi tệp, lịch sử từ AI-LMS (mục 5.4 đến 5.7) và Trợ lý AI lập trình "
                      f"(chương 6) mang nhãn {DEV}: đã kiểm thử tự động và thử với dữ liệu mẫu, chưa chạy trên máy chủ thật.")

    box = doc.find("Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin", "tbl")
    doc.set_note(box, "Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, "
                      "https://ai-tech.vlu.edu.vn) ngày 07/12/2026, có dữ liệu đào tạo thật: danh mục từ AI-LMS và Lớp HP, người "
                      "học của Học kỳ 252 (mục 5.2). Đăng ký học phần Học kỳ 252 (mục 2.2) mở từ 17:02 ngày 07/12/2026 đến 23:59 "
                      "ngày 20/12/2026. Các Tổ chức khác, kể cả AI-TECH Center, chạy Bản Doanh nghiệp. Dùng ứng dụng Windows, "
                      "Android, Linux hiện hành (trang phát hành https://github.com/hoangleminhvlu/ai-workspace/releases/latest): "
                      "lần đầu mở, nhập địa chỉ AI Gateway của Khoa (https://ai-tech.vlu.edu.vn) rồi đăng nhập; mục Lớp Học phần "
                      "có ngay trong ứng dụng. Ứng dụng riêng **iThunder AI Workspace EDU** (có thêm Trợ lý AI lập trình, chương "
                      f"6) đang chuẩn bị, sẽ phát hành tại {REL} và cài song song được với ứng dụng hiện hành. Từ ngày "
                      "09/12/2026, bản Web của các Tổ chức đóng lại; Khoa CNTT vẫn mở bản Web trong thời gian đăng ký học phần "
                      "(tới 20/12/2026), sau đó dùng ứng dụng như các Tổ chức khác. Ứng dụng cho iPhone, iPad, máy Mac đang được "
                      "build thử, chưa phát hành (TL1, mục 2.8): sau khi bản Web đóng, người chỉ có các thiết bị này dùng máy "
                      "Windows, máy Linux (ứng dụng Linux bản thử nghiệm, TL1 mục 2.8) hoặc điện thoại Android (ví dụ máy của "
                      "phòng thực hành), hoặc liên hệ Khoa.")

    # ---- 5.1: tách kho Bản Giáo dục, gói triển khai
    body = para_with(doc, "Trên máy chủ AI Platform của Tổ chức giáo dục (vd. AI OS riêng của Khoa), thêm vào .env")
    p = para_with(doc, "Ngày 09/12/2026, các Tổ chức được cập nhật bằng gói triển khai dùng chung (TL2, mục 9.4).")
    p = doc.para_after(p, body,
                       f"{DEV} Ngày {DATE}, bản 6.12.11 đóng băng: kho của Bản Doanh nghiệp (iThunder-AI-OS, ai-workspace) chỉ "
                       "nhận sửa lỗi cho 6.12.x. Bản Giáo dục chuyển sang kho mã nguồn riêng tách từ 6.12.11, giữ lịch sử, trong "
                       "đó EDITION=edu là mặc định; chức năng mới, như Trợ lý AI lập trình (chương 6), chỉ làm ở Bản Giáo dục. "
                       "AI Workspace Bản Giáo dục là ứng dụng riêng iThunder AI Workspace EDU (mã định danh "
                       f"vn.aitech.aiworkspace.edu), cài song song với ứng dụng 6.12.x; bản phát hành đăng tại {REL} (chỉ có bản "
                       "phát hành, không có mã nguồn), nút tải ứng dụng của bản Web EDU trỏ tới đó.")
    doc.para_after(p, body,
                   f"{DEV} Gói triển khai Bản Giáo dục ({DATE}, chưa chạy ở Tổ chức nào): gói AI Platform nhận bản đang chạy "
                   "c6a5060 (hoặc 52eabe7) hay 6.12.11 (ac2a7ae), dừng nếu .env không ghi EDITION=edu (Tổ chức Doanh nghiệp "
                   "giữ 6.12.x), không sửa .env, tự kiểm tra và tự quay lui như gói 09/12/2026; gói Web dừng nếu AI Gateway "
                   "không chạy Bản Giáo dục và giữ API_GATEWAY_URL của Tổ chức. Chạy gói AI Platform trước. Khi trang phát "
                   f"hành {REL} chưa có bản nào, nên chạy gói Web với WEB_APP=open để người dùng vẫn vào được bản Web.")

    # ---- Chương 6
    h1_tpl, h2_tpl = "5. Cài đặt và chuyển đổi từ AI-LMS", "5.8. Bảo mật"
    bullet = para_with(doc, "Tải tệp Lưu trữ AI-LMS và thao tác quản trị được ghi nhật ký định danh.")
    step = para_with(doc, "Trong thời gian song song: parallel_sync.py --apply hằng đêm")
    width = shot_width(doc, CAP)
    gap = copy.deepcopy(blank_para(doc))
    bullet.addnext(gap)
    h1 = clone_heading(doc, h1_tpl, gap, "6. Trợ lý AI lập trình")

    def h2(anchor, text):
        return clone_heading(doc, h2_tpl, anchor, text)

    x = h2(h1, "6.1. Trợ lý AI lập trình là gì?")
    x = doc.para_after(x, body,
                       f"{DEV} Trợ lý AI lập trình là phần mềm chạy trên máy tính của bạn, đọc mã nguồn, sửa tệp và chạy lệnh "
                       "theo yêu cầu, như OpenCode, Qwen Code, Claude Code, Cline, Continue, Aider. Trong Bản Giáo dục, các phần "
                       "mềm này dùng được mô hình AI On-Premise của Trường / Khoa qua AI Gateway, bằng một **khóa Trợ lý AI** do "
                       "bạn tự tạo, thay vì mỗi người mua gói dịch vụ AI riêng. Mã nguồn bài tập, đồ án được xử lý trên Máy chủ AI "
                       "của Tổ chức, không gửi ra Internet; AI Gateway ghi sổ AI Tokens theo từng người và áp hạn mức.")
    for m in ["**Ai được dùng**: mặc định Quản trị, Quản trị Đơn vị (Trưởng Bộ môn), **Giảng viên** và Nhân viên "
              "(AGENT_API_ROLES). **Sinh viên chưa được dùng** theo mặc định: Tổ chức thêm vai trò Sinh viên (shared) vào "
              "AGENT_API_ROLES khi muốn cho sinh viên dùng, ví dụ trong môn lập trình hay đồ án (mục 6.4).",
              "**Khi nào thấy**: Tổ chức đã cập nhật AI Platform Bản Giáo dục và bật chức năng (chưa Tổ chức nào bật). Trên "
              "bản Web EDU hoặc ứng dụng iThunder AI Workspace EDU, gõ lệnh **/agents** trong khung Chat để mở trang **Trợ lý "
              "AI lập trình**. Trang báo Tổ chức chưa bật, hoặc vai trò chưa được tạo khóa, nếu chưa đủ điều "
              "kiện. Ứng dụng 6.12.x không có trang này.",
              "**Hạn mức hôm nay**: số AI Tokens các Trợ lý AI của bạn đã dùng trong ngày so với hạn mức của vai trò (mặc "
              "định 1.000.000; Quản trị Đơn vị 2.000.000; Quản trị không giới hạn), giờ làm mới và số lượt đang chạy cùng lúc "
              "(mặc định tối đa 2). Từ 80% hạn mức, thanh chuyển màu cam; hết hạn mức thì Trợ lý AI nhận lỗi 429 tới giờ làm "
              "mới."]:
        x = doc.para_after(x, bullet, m)
    gap = copy.deepcopy(blank_para(doc))
    x.addnext(gap)

    x = h2(gap, "6.2. Tạo khóa và cấu hình phần mềm")
    for n, m in enumerate([
            "Gõ lệnh **/agents** để mở trang **Trợ lý AI lập trình**, bấm **Tạo khóa**. Đặt tên theo máy và phần mềm (ví dụ OpenCode máy phòng "
            "Lab) để dễ nhận ra khi cần thu hồi.",
            "Chọn **Hạn dùng** (mặc định 30 ngày, tối đa 90) và **Phạm vi**: **Gọi mô hình** luôn có; **Kho Tri thức, Kho Dữ "
            "liệu qua MCP** cho phép Trợ lý AI đọc Kho theo quyền của bạn (ví dụ Kho Lớp, Kho Môn); **Mô hình On-Clouds** chỉ "
            "hiện khi Tổ chức cho phép, kèm khuyến cáo mã nguồn sẽ được gửi ra ngoài Tổ chức.",
            "Bấm **Tạo khóa** trong hộp thoại. Khóa (bắt đầu bằng ith_) chỉ hiện **một lần**: bấm **Sao chép** ngay. AI "
            "Gateway không lưu khóa, không hiện lại được.",
            "Ở mục **Cấu hình mẫu**, chọn khung đúng phần mềm (Claude Code, OpenCode hoặc phần mềm dùng API tương thích "
            "OpenAI như Qwen Code, Cline, Continue, Aider), bấm **+ khóa** để chép cấu hình kèm khóa vừa tạo, rồi dán vào "
            "máy theo hướng dẫn của phần mềm đó. Chọn mô hình **auto** để AI Gateway tự chọn mô hình lập trình On-Premise "
            "gọi được công cụ."], start=1):
        x = doc.step_after(x, step, n, m)
    x = insert_picture(doc, x, SHOT("tl3_14_agents.png"),
                       "Trợ lý AI lập trình của giảng viên: hạn mức hôm nay, các khóa và cấu hình mẫu (dữ liệu mẫu)", width, CAP)
    for m in ["**Danh sách khóa**: tên, phần đầu của khóa, phạm vi, hạn dùng, lần dùng gần nhất và phần mềm đã dùng khóa. Khóa "
              "hết hạn hoặc đã thu hồi vẫn hiện để đối chiếu. Mỗi người có tối đa 5 khóa còn hiệu lực.",
              "**Địa chỉ AI Gateway** trong cấu hình mẫu lấy theo Tổ chức: https://<IP_AI_GATEWAY>/api/agent/v1 cho phần mềm "
              "tương thích OpenAI, https://<IP_AI_GATEWAY>/api/agent cho Claude Code, https://<IP_AI_GATEWAY>/api/mcp cho MCP."]:
        x = doc.para_after(x, bullet, m)
    gap = copy.deepcopy(blank_para(doc))
    x.addnext(gap)

    x = h2(gap, "6.3. Thu hồi khóa, dùng trong học tập")
    for m in ["**Thu hồi**: bấm **Thu hồi** ở khóa bị lộ, máy bị mất, máy phòng thực hành đã dùng xong hoặc không còn dùng. "
              "Phần mềm đang dùng khóa đó bị từ chối ngay (lỗi 401). Cần dùng tiếp thì tạo khóa mới.",
              "**Quyền theo vai trò hiện tại**: mỗi lần Trợ lý AI gọi, AI Gateway kiểm tra lại tài khoản trên OpenLDAP. Tài "
              "khoản bị tạm khóa, sinh viên dừng học hay đã tốt nghiệp (vai trò không còn được dùng) thì mọi khóa ngưng; vai "
              "trò bị hạ thì khóa chỉ còn quyền của vai trò mới.",
              "**Quản trị viên** thấy thêm mục **Khóa Trợ lý AI của Tổ chức**: mọi khóa của mọi người (chỉ phần đầu, không hiện "
              "khóa), lọc theo mã người dùng, thu hồi khóa; thao tác được ghi nhật ký. Tab AI Tokens (TL1, Phụ lục C.5) có thêm "
              "kênh Trợ lý AI lập trình.",
              "**Trong môn học**: dùng Trợ lý AI cho bài tập, bài thi, đồ án theo quy định của giảng viên và của môn. Trợ lý AI "
              "không đọc được bài nộp, bài thi, hồ sơ tốt nghiệp (lưu ngoài Kho Lớp, mục 5.8)."]:
        x = doc.para_after(x, bullet, m)
    gap = copy.deepcopy(blank_para(doc))
    x.addnext(gap)
    x = doc.note_after(gap, "Lưu ý",
                       "Giữ khóa như PassCode: không gửi cho bạn cùng lớp, không đưa vào mã nguồn hay kho Git (kể cả kho bài "
                       "tập), không dán vào trang web lạ. Giữ chế độ hỏi quyền của Trợ lý AI trước khi sửa tệp, chạy lệnh; "
                       "không dùng các tùy chọn bỏ qua quyền. Trợ lý AI chạy với quyền của bạn trên máy, nên vẫn có thể truy cập "
                       "mạng, cơ sở dữ liệu hay khóa bí mật trên máy dù chỉ mở một thư mục. Kiểm tra lại mã do AI viết trước "
                       "khi nộp hay dùng.", blank_template=blank_para(doc))

    x = h2(x, "6.4. Bật Trợ lý AI lập trình trên máy chủ")
    x = doc.para_after(x, body,
                       f"{DEV} Dành cho kỹ sư vận hành. Sau khi cập nhật AI Platform Bản Giáo dục (mục 5.1), chức năng vẫn tắt "
                       "(AGENT_API_ENABLED=false). Thêm vào .env rồi khởi động lại AI Platform:")
    for m in ["AGENT_API_ENABLED=true: bật khóa Trợ lý AI và API /api/agent (tương thích OpenAI tại /api/agent/v1, Anthropic "
              "tại /api/agent cho Claude Code); MCP /api/mcp nhận khóa có phạm vi MCP. Bảng iAIP_agent_keys tự tạo, chỉ lưu "
              "SHA-256 và phần đầu của khóa.",
              "AGENT_API_ROLES (mặc định admin,manager,active,member): vai trò được tạo, dùng khóa; thêm shared để sinh viên "
              "dùng được. AGENT_ADMIN_ROLES (mặc định admin): xem, thu hồi khóa của mọi người.",
              "AGENT_API_DAILY_TOKENS (mặc định admin:0,manager:2000000,*:1000000; 0 là không giới hạn), "
              "AGENT_API_CONCURRENCY_PER_USER (2), AGENT_API_CONCURRENCY_TOTAL (8, đếm trong mỗi tiến trình uvicorn): bảo vệ "
              "Máy chủ AI khi cả lớp cùng dùng; với lớp đông, giảm hạn mức sinh viên hoặc tăng Máy chủ AI.",
              "AGENT_API_ONCLOUDS (mặc định off): mã nguồn là dữ liệu nội bộ nên không gửi lên On-Clouds; allow chỉ cho khóa có "
              "phạm vi On-Clouds và vai trò thuộc AI_ONCLOUDS_ROLES, dùng khóa API On-Clouds do Quản trị viên nhập.",
              "nginx chuyển cả /api/agent/ về AI Platform, cho phép câu trả lời dài và không đệm luồng trả lời (như /api/ hiện "
              "có). Chi tiết thiết kế: agent_gateway/README.md trong kho mã nguồn Bản Giáo dục."]:
        x = doc.para_after(x, bullet, m)
    doc.para_after(x, body,
                   f"Đã thử ngày {DATE} trên máy phát triển: bộ kiểm thử tests/agent_gateway và MCP đạt với EDITION=edu; gói "
                   "triển khai thử trên bản tạm (bật, tắt, quay lui); ảnh màn hình dùng dữ liệu mẫu. Ngày 11/12/2026 đã thử với "
                   "OpenLDAP thật (chỉ đọc), Ollama thật (stream, gọi công cụ), thư viện openai và anthropic chính thức. Chưa "
                   "thử: máy chủ của Tổ chức, nginx thật, phần mềm Claude Code, OpenCode thật qua AI Gateway thật, cả lớp dùng "
                   "cùng lúc. Chất lượng gọi công cụ của mô hình On-Premise với từng Trợ lý AI chưa đo, không cam kết số liệu.")

    renumber_shots(doc)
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
