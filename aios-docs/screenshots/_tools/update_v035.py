# -*- coding: utf-8 -*-
"""TL2 bản 0.35 (11/12/2026): AI Gateway cho Trợ lý AI lập trình (agent_gateway/). Mã ở iThunder-AI-OS nhánh
agent-gateway-design (PR #17, CHƯA hợp nhất), giao diện ai-workspace nhánh agent-gateway-ui (CHƯA hợp nhất), nên mọi nội dung
mới ghi ĐANG PHÁT TRIỂN.
- Trang bìa; "Những điểm mới trong bản 0.35"; mục mới 8.11; 8.4; 10.1; 11.1 (lệnh, kết quả); Phụ lục A.4, B, C, G.
Đầu vào: TL2 bản 0.34 ĐÃ điền mục lục. Đầu ra: bản 0.35 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v035.py <TL2_v034.docx> <thư mục ra>"""
import copy
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, clone_heading, new_section, unfill_toc  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
DATE = "11/12/2026"
LBL = "[[ĐANG PHÁT TRIỂN]]"

SECTION = [
    f"{LBL} Trợ lý AI lập trình (OpenCode, Qwen Code, Claude Code, Cline, Continue, Aider...) chạy trên máy của người dùng "
    "và gọi mô hình AI On-Premise của Tổ chức qua AI Gateway, bằng khóa Trợ lý AI do người dùng tự tạo. Mô hình học từ "
    "Orca (phần mềm điều phối nhiều Trợ lý AI, mỗi Trợ lý dùng gói dịch vụ riêng của người dùng): ở đây Tổ chức cung cấp "
    "mô hình, kiểm soát quyền, hạn mức và ghi sổ AI Tokens; mã nguồn không rời Tổ chức. AI Gateway chỉ chuyển tiếp yêu cầu "
    "(không qua LangChain, không RAG): tool calls, stream giữ nguyên định dạng của giao thức. Mã ở agent_gateway/ "
    "(iThunder-AI-OS PR #17, nhánh agent-gateway-design, chưa hợp nhất; thiết kế agent_gateway/README.md), giao diện "
    "AI Workspace trang /agents (ai-workspace nhánh agent-gateway-ui, chưa hợp nhất). Tắt mặc định (AGENT_API_ENABLED=false).",
]
BULLETS = [
    "Khóa Trợ lý AI: dạng ith_ và 43 ký tự base62; bảng iAIP_agent_keys chỉ lưu SHA-256 và 12 ký tự đầu, khóa gốc trả một "
    "lần khi tạo. Chỉ tạo từ phiên đăng nhập đầy đủ (JWT đã qua FaceID) của vai trò trong AGENT_API_ROLES (mặc định admin, "
    "manager, active, member); hạn mặc định 30, tối đa 90 ngày; 5 khóa còn hiệu lực mỗi người. Phạm vi: models (luôn có), "
    "mcp, onclouds. Tạo, thu hồi ghi nhật ký Định danh agent.key.create, agent.key.revoke, agent.key.revoke_admin; "
    "AGENT_ADMIN_ROLES (mặc định admin) xem và thu hồi khóa của mọi người.",
    "Vai trò hiện hành: mỗi lượt gọi, vai trò dùng là vai trò thấp hơn giữa vai trò lúc tạo khóa và vai trò hiện tại trên "
    "OpenLDAP (đệm ACCOUNT_STATUS_CACHE_SECONDS); tài khoản bị tạm khóa, thu hồi hoặc không còn trong OpenLDAP bị từ chối. "
    "OpenLDAP không phản hồi thì dùng vai trò lúc tạo khóa. Yêu cầu có header Origin (từ trình duyệt) bị từ chối.",
    "API tương thích OpenAI tại /api/agent/v1 (GET /models, POST /chat/completions) và Anthropic tại /api/agent "
    "(SDK tự thêm /v1/messages; POST /v1/messages, /v1/messages/count_tokens), GET /v1/usage. Khóa gửi bằng Authorization: "
    "Bearer hoặc x-api-key. Yêu cầu tối đa 8 MB (AGENT_API_MAX_BODY_MB), chờ tối đa 600 giây giữa hai gói dữ liệu "
    "(AGENT_API_TIMEOUT_SECONDS). /v1/messages cần Ollama từ 0.14 trên Máy chủ AI.",
    "Chọn mô hình: tên mô hình On-Premise gọi thẳng; auto dùng chế độ Tự động (mục 8.10) với loại câu hỏi lập trình, độ khó "
    "nặng, chỉ xét mô hình On-Premise có khả năng gọi công cụ (capabilities tools của Ollama). Tên claude-* mặc định chuyển "
    "thành auto (AGENT_MODEL_ALIASES), để Claude Code chạy được mà không sửa tên mô hình. Lỗi Máy chủ AI trước byte đầu "
    "tiên thì thử mô hình On-Premise kế tiếp. Header x-ithunder-model, x-ithunder-runtime cho biết mô hình đã dùng.",
    "On-Clouds tắt mặc định (AGENT_API_ONCLOUDS=off) vì mã nguồn là dữ liệu nội bộ. Đặt allow thì khóa có phạm vi onclouds "
    "và vai trò thuộc AI_ONCLOUDS_ROLES gọi được mô hình On-Clouds bằng khóa API của Tổ chức (mục 5.6); giao diện tạo khóa "
    "hiện khuyến cáo. Mô hình -cloud của Ollama cũng tính là On-Clouds.",
    "Hạn mức: tối đa 2 lượt cùng lúc mỗi người (AGENT_API_CONCURRENCY_PER_USER), 8 toàn AI Platform "
    "(AGENT_API_CONCURRENCY_TOTAL), đếm trong bộ nhớ của từng tiến trình; AI Tokens mỗi ngày theo vai trò "
    "(AGENT_API_DAILY_TOKENS, mặc định admin không giới hạn, manager 2.000.000, vai trò khác 1.000.000) tính từ sổ AI Tokens. "
    "Vượt hạn mức trả 429 kèm Retry-After; từ 80% thêm header x-ithunder-quota-warning.",
    "Sổ AI Tokens (mục 8.9): mỗi lượt ghi kênh agent, cột client (phần mềm gọi, từ User-Agent) và agent_key_id. Tab AI "
    "Tokens có thêm kênh Trợ lý AI lập trình.",
    "MCP: POST /api/mcp nhận khóa có phạm vi mcp (mục 8.4); công cụ chạy theo vai trò hiện hành của khóa. Khóa không hết "
    "hạn theo PassTime như JWT nên hợp với Trợ lý AI chạy lâu.",
]
AFTER = [
    "Giao diện AI Workspace (TL1, mục 9.3): trang Trợ lý AI lập trình (lệnh /agents) có hạn mức hôm nay (GET "
    "/api/agent/usage), tạo, thu hồi khóa, cấu hình mẫu Claude Code, OpenCode, phần mềm tương thích OpenAI; mục quản trị "
    "cho AGENT_ADMIN_ROLES. Cần build lại ứng dụng Windows, Android, Linux; Apple qua CI. Triển khai AI Platform trước.",
    "AI Gateway (nginx) chuyển nguyên /api/ nên không cần thêm location; với câu trả lời dài cần proxy_read_timeout và tắt "
    "proxy_buffering cho /api/agent/ (chưa thử trên máy chủ thật). Đã thử trên máy phát triển ngày "
    f"{DATE}: OpenLDAP thật (chỉ đọc), Ollama thật với gpt-oss:120B (stream, tool calls), thư viện openai và anthropic chính "
    "thức, MCP bằng khóa. Chưa thử: phần mềm Claude Code thật, nhà cung cấp On-Clouds thật, tải song song thật, máy chủ Tổ "
    "chức. Chất lượng gọi công cụ của mô hình On-Premise với từng Trợ lý AI chưa đo, không cam kết số liệu.",
]


def para(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def cell_replace(doc, t, needle, col, old, new):
    r = doc.find_row(t, needle)
    text = doc.text_of(t.cell(r, col)._tc)
    assert old in text, (needle, old)
    doc.set_cell(t, r, col, text.replace(old, new), code=False)


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.35, bản dự thảo ngày {DATE} (cập nhật bản 0.34: AI Gateway cho Trợ lý AI lập trình)")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1,
                 "mô tả ở mục 7.8, chưa triển khai;",
                 "mô tả ở mục 7.8, chưa triển khai; nhánh agent-gateway-design (AI Gateway cho Trợ lý AI lập trình, PR #17, "
                 "chưa hợp nhất) mô tả ở mục 8.11;")

    new_section(doc, "Những điểm mới trong bản 0.34", "Những điểm mới trong bản 0.35",
                f"AI Gateway cho Trợ lý AI lập trình {LBL} (iThunder-AI-OS PR #17, nhánh agent-gateway-design; giao diện "
                "ai-workspace nhánh agent-gateway-ui). Chưa hợp nhất, chưa có gói triển khai, tắt mặc định:",
                "Metadata cho Kho Dữ liệu  ĐANG PHÁT TRIỂN  (iThunder-AI-OS PR #16",
                "Metadata từng tệp theo mẫu (Dublin Core",
                [("Khóa Trợ lý AI; API tương thích OpenAI và Anthropic cho OpenCode, Qwen Code, Claude Code; chọn mô hình auto; "
                  "hạn mức; On-Clouds tắt mặc định", "8.11"),
                 ("MCP Server nhận khóa Trợ lý AI có phạm vi mcp; kênh agent trong sổ AI Tokens", "8.4, 8.9, 8.11"),
                 ("Bảo mật khóa; API /api/agent; bảng iAIP_agent_keys; biến AGENT_*; kiểm thử",
                  "10.1, 11.1, A.4, B, C")])

    # ---- 8.11 (trước tiêu đề 9)
    anchor = doc.heading("9. Vận hành").getprevious()
    h = clone_heading(doc, "8.10. AI Gateway tự chọn mô hình (chế độ Tự động)", anchor,
                      "8.11. AI Gateway cho Trợ lý AI lập trình")
    tpl = para(doc, "Chia đoạn (knowledge/chunking.py)")
    bullet = para(doc, "Một chiều, từ đám mây về Kho.")
    last = h
    for text in SECTION:
        last = doc.para_after(last, tpl, text)
    for text in BULLETS:
        last = doc.para_after(last, bullet, text)
    for text in AFTER:
        last = doc.para_after(last, tpl, text)

    # ---- 8.4
    p = para(doc, "Endpoint POST /api/mcp, chuẩn Streamable HTTP")
    doc.para_after(p, p, f"{LBL} Khi AGENT_API_ENABLED=true, /api/mcp nhận thêm khóa Trợ lý AI ith_... có phạm vi mcp "
                         "(Authorization: Bearer hoặc x-api-key), công cụ theo vai trò hiện hành của khóa; khóa dùng từ trình "
                         "duyệt (có Origin) bị từ chối (mục 8.11).")

    # ---- 10.1
    p = para(doc, "Metadata cho Kho Dữ liệu: quyền theo Kho, sửa ở kho cấp Tổ chức")
    doc.para_after(p, p, f"{LBL} Khóa Trợ lý AI: chỉ lưu SHA-256, khóa gốc hiện một lần; chỉ tạo từ phiên đã qua FaceID; mỗi "
                         "lượt kiểm tra lại tài khoản, vai trò trên OpenLDAP; từ chối yêu cầu có Origin; nhật ký hệ thống che "
                         "khóa ith_; On-Clouds tắt mặc định; hạn mức đồng thời và AI Tokens mỗi ngày; tạo, thu hồi ghi nhật ký "
                         "(mục 8.11).")

    # ---- 11.1
    t = doc.table("$AIP tests/identity/run_all.py")
    cell = t.cell(0, 0)
    lines = [doc.text_of(x) for x in cell._tc.findall(qn("w:p"))]
    i = lines.index("$AIP tests/data_meta/test_data_meta.py   # Metadata Kho Dữ liệu; phần 4 dùng PostgreSQL thật nếu có")
    lines[i + 1:i + 1] = ["$AIP tests/agent_gateway/test_agent_keys.py   # khóa Trợ lý AI, API quản lý khóa",
                          "$AIP tests/agent_gateway/test_agent_api.py    # /api/agent/v1, /messages, hạn mức (Máy chủ AI giả lập)",
                          "$AIP tests/agent_gateway/test_agent_mcp.py    # /api/mcp bằng khóa Trợ lý AI"]
    j = lines.index("$AIP tests/ai_usage/test_ai_usage_db.py   # sổ AI Tokens, mã Tổ chức tạm")
    lines.insert(j + 1, "$AIP tests/agent_gateway/test_agent_keys_db.py   # bảng iAIP_agent_keys, mã Tổ chức tạm")
    doc.set_code(t, lines)
    t = doc.table("Kết quả ngày 20/11/2026")
    r = doc.find_row(t, "tests/identity/test_22_data_metadata.py")
    doc.add_row(t, ["tests/agent_gateway/ (test_agent_keys, test_agent_api, test_agent_mcp, test_agent_keys_db)",
                    f"Đạt ({DATE}, nhánh agent-gateway-design)",
                    "Máy chủ AI, nhà cung cấp On-Clouds giả lập (httpx MockTransport); test_agent_keys_db trên PostgreSQL thật, "
                    "mã Tổ chức tạm, dọn sạch"], like=r, after=r)

    # ---- Phụ lục A.4
    t = doc.table("GET /api/mcp/info, /api/mcp/tools")
    r = doc.find_row(t, "GET, POST /api/mcp/servers")
    for row in [["GET /api/agent/config, /api/agent/usage; GET, POST /api/agent/keys; DELETE /api/agent/keys/{id}",
                 "Trợ lý AI lập trình (mục 8.11, chưa hợp nhất), JWT: cấu hình, hạn mức hôm nay, khóa của mình (khóa gốc trả "
                 "một lần khi tạo), thu hồi"],
                ["GET /api/agent/admin/keys; DELETE /api/agent/admin/keys/{id}", "AGENT_ADMIN_ROLES: mọi khóa của Tổ chức, "
                 "lọc theo user_id; thu hồi"],
                ["GET /api/agent/v1/models, /v1/usage; POST /api/agent/v1/chat/completions, /v1/messages, "
                 "/v1/messages/count_tokens", "Khóa Trợ lý AI: API tương thích OpenAI và Anthropic, chuyển tiếp tới Máy chủ AI; "
                 "429 khi vượt hạn mức"]]:
        r = doc.add_row(t, row, like=r, after=r)

    # ---- Phụ lục B
    t = doc.table("langchain_pg_collection, langchain_pg_embedding")
    r = doc.find_row(t, "iAIP_data_meta_templates, iAIP_data_metadata")
    doc.add_row(t, ["iAIP_agent_keys", "Khóa Trợ lý AI: SHA-256, 12 ký tự đầu, phạm vi, hạn, lần dùng cuối, phần mềm gọi, thu "
                    "hồi (mục 8.11). iAIP_ai_usage thêm cột client, agent_key_id", "mã nguồn"], like=r, after=r)

    # ---- Phụ lục C
    t = doc.table("MODEL_ROUTER_ENABLED, MODEL_ROUTER_DEFAULT_AUTO")
    r = doc.find_row(t, "Metadata cho Kho Dữ liệu")
    doc.add_row(t, ["Trợ lý AI lập trình", "AGENT_API_ENABLED, AGENT_API_ROLES, AGENT_ADMIN_ROLES, AGENT_API_ONCLOUDS, "
                    "AGENT_KEY_DEFAULT_DAYS, AGENT_KEY_MAX_DAYS, AGENT_KEY_MAX_PER_USER, AGENT_API_MAX_BODY_MB, "
                    "AGENT_API_TIMEOUT_SECONDS, AGENT_API_CONCURRENCY_PER_USER, AGENT_API_CONCURRENCY_TOTAL, "
                    "AGENT_API_DAILY_TOKENS, AGENT_MODEL_ALIASES (mục 8.11)"], like=r, after=r)
    t = doc.table("Phiên JWT")
    r = len(t.rows) - 1
    doc.add_row(t, ["Trợ lý AI lập trình", "Khóa 30 ngày (tối đa 90), 5 khóa mỗi người; yêu cầu 8 MB; chờ 600 giây; 2 lượt "
                    "cùng lúc mỗi người, 8 toàn AI Platform; AI Tokens mỗi ngày: manager 2.000.000, vai trò khác 1.000.000, "
                    "admin không giới hạn; cảnh báo từ 80%"], like=r, after=r)

    # ---- Phụ lục G
    t = doc.table("Căn cứ chính của nội dung hiện trạng")
    cell_replace(doc, t, "Mã nguồn ai-platform", 0, "giao diện AI Workspace 6.12.11 (ai-workspace PR #40, #41)",
                 "giao diện AI Workspace 6.12.11 (ai-workspace PR #40, #41), AI Gateway cho Trợ lý AI lập trình "
                 "(iThunder-AI-OS PR #17 và nhánh agent-gateway-design, ai-workspace nhánh agent-gateway-ui, chưa hợp nhất)")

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
