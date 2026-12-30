# -*- coding: utf-8 -*-
"""TL2 bản 0.27 (06/12/2026): AI Gateway tự chọn mô hình LLM, chế độ Tự động Giai đoạn 1 (iThunder-AI-OS PR #14,
ai-workspace PR #28; đã hợp nhất, chưa triển khai nên nhãn ĐANG PHÁT TRIỂN).
- Trang bìa; mục "Những điểm mới trong bản 0.27"; mục mới 8.10; 5.6, 8.9, 9.4, 11.3, 12.2, Phụ lục A, B, C, G.
Đầu vào: TL2 bản 0.26 ĐÃ điền mục lục. Đầu ra: bản 0.27 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v027.py <TL2_v026.docx> <thư mục ra>"""
import copy
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import blank_para, clone_heading, clone_table, new_section, unfill_toc  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
DATE = "06/12/2026"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def para(doc, needle):
    hits = [p for p in doc.body.iter(f"{{{W}}}p") if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


SECTION = [
    "[[ĐANG PHÁT TRIỂN]] (iThunder-AI-OS PR #14, ai-workspace PR #28). Người dùng chọn **Tự động (AI Gateway chọn mô "
    "hình)** ở ô chọn mô hình của AI Chat/Work hoặc ô Trợ lý AI dùng của hội thoại; máy trạm gửi aimodel = auto. AI Gateway "
    "(model_router/) đọc từng câu hỏi rồi chọn mô hình LLM. Nguyên tắc của Tổ chức: **ưu tiên Tri thức nội bộ và mô hình "
    "On-Premise; chỉ dùng mô hình On-Clouds khi vai trò được dùng (AI_ONCLOUDS_ROLES; hội thoại nhóm: vai trò cao nhất) và "
    "có khuyến cáo**. Người dùng vẫn chọn tay một mô hình như trước.",

    "**Phân loại câu hỏi** (intents.py): luật trên câu hỏi đã bỏ dấu tiếng Việt nhận 11 ý định (trò chuyện, hỏi đáp chung, "
    "hỏi đáp Tri thức nội bộ, lập trình, phân tích, soạn thảo, sáng tác, tóm tắt, dịch thuật, tính toán và dữ liệu, thời sự) "
    "và độ phức tạp nhẹ / vừa / nặng; câu hỏi nối tiếp ngắn được phân loại cùng câu hỏi liền trước. Giai đoạn 1 không gọi "
    "thêm mô hình để phân loại nên không tăng thời gian chờ.",

    "**Chấm điểm** (profiles.py, policy.py): mỗi mô hình có hồ sơ điểm 0 đến 5 theo ý định, tốc độ, chi phí. Mô hình "
    "On-Premise suy ra từ số tham số, tên (coder, gpt-oss, r1...) và capabilities của Ollama; mô hình On-Clouds theo bảng "
    "đã biết (Claude, GPT, Gemini, Grok, DeepSeek, Perplexity Sonar). Mô hình On-Premise được chọn theo chất lượng với ý "
    "định, tốc độ theo độ phức tạp, cộng điểm khi đang nạp sẵn trên GPU (/api/ps), là mô hình mặc định, hoặc gọi được công "
    "cụ khi hỏi Kho.",

    "**Khuyến cáo On-Clouds**: Máy chủ AI nội bộ không có mô hình nào (unavailable); câu hỏi thời sự và Tổ chức có mô hình "
    "tự tra Internet như Perplexity Sonar (web); tác vụ nặng (lập trình, phân tích, tính toán, tóm tắt, soạn thảo) mà mô "
    "hình On-Clouds tốt nhất hơn mô hình On-Premise tốt nhất từ MODEL_ROUTER_CLOUD_GAIN điểm (quality). Có khuyến cáo nhưng "
    "không chuyển khi vai trò không được dùng (ghi khuyến cáo dưới câu trả lời, gợi ý liên hệ Quản trị viên), khi "
    "MODEL_ROUTER_ONCLOUDS = off, hoặc khi dùng dữ liệu nội bộ.",

    "**Dữ liệu nội bộ không rời Tổ chức** (MODEL_ROUTER_INTERNAL_ONPREM): câu hỏi về Kho / tài liệu, gọi tên kho, chọn kho "
    "tra thêm, tệp đính kèm thì không chuyển On-Clouds. Câu hỏi đã định chuyển On-Clouds mà truy xuất được đoạn tri thức "
    "từ Kho thì quay về mô hình On-Premise tốt nhất, dựng lại prompt (không truy xuất lại) và gửi lại sự kiện meta start. "
    "Không có mô hình On-Premise nào thì báo lỗi như khi chọn tay, không đưa dữ liệu nội bộ lên On-Clouds.",

    "**Dự phòng**: mô hình được chọn lỗi trước khi sinh được chữ nào thì AI Gateway trả lời lại một lần bằng mô hình "
    "On-Premise kế tiếp (không dùng công cụ).",

    "**Minh bạch, đo lường**: meta.route của câu trả lời (intent, complexity, escalated, recommend, blocked, "
    "recommended_model, reason, note) được lưu cùng câu trả lời; giao diện hiện nhãn Tự động · <loại câu hỏi> (lý do khi rê "
    "chuột) và khuyến cáo dưới câu trả lời. Sổ AI Tokens ghi cột route_intent (mục 8.9). Nhật ký [Model Router] ghi ý định, "
    "mô hình, khuyến cáo, không ghi nội dung câu hỏi.",

    "**Hồ sơ mô hình của Tổ chức**: chép model_profiles.json.example thành model_profiles.json (cạnh ai_runtimes.json) để "
    "chỉnh điểm chung (quality), điểm theo ý định (intents), speed, cost, web; auto = false loại một mô hình khỏi chế độ Tự "
    "động (vẫn chọn tay được). AI Platform tự đọc lại khi tập tin đổi; tập tin lỗi thì dùng hồ sơ tự suy ra và ghi nhật ký.",
]

CONFIG = [
    ("MODEL_ROUTER_ENABLED", "Bật chế độ Tự động (mặc định true)"),
    ("MODEL_ROUTER_DEFAULT_AUTO", "Máy trạm chưa chọn mô hình thì chọn sẵn Tự động (mặc định false)"),
    ("MODEL_ROUTER_ONCLOUDS", "recommend: chuyển On-Clouds khi có khuyến cáo và được quyền; off: luôn On-Premise"),
    ("MODEL_ROUTER_CLOUD_GAIN", "Chênh lệch điểm (0 đến 5) để khuyến cáo On-Clouds cho tác vụ nặng (mặc định 1.0)"),
    ("MODEL_ROUTER_INTERNAL_ONPREM", "Câu trả lời dùng dữ liệu nội bộ luôn On-Premise (mặc định true)"),
    ("MODEL_ROUTER_MODE", "balanced, fast (ưu tiên tốc độ) hoặc quality (ưu tiên chất lượng)"),
    ("MODEL_ROUTER_PROFILES_FILE", "Đường dẫn model_profiles.json"),
]

AFTER = ("Kiểm thử: tests/model_router/test_model_router.py, tests/identity/test_20_model_router.py. Chi tiết thiết kế: "
         "model_router/README.md. Giai đoạn 2 (phân loại bằng vector khi luật không chắc, độ trễ học từ sổ AI Tokens, giao diện "
         "quản trị hồ sơ mô hình) và Giai đoạn 3 (học từ đánh giá câu trả lời, hạn mức theo đơn vị) là [[ĐỊNH HƯỚNG]].")


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.27, bản dự thảo ngày {DATE} (cập nhật bản 0.26: AI Gateway tự chọn mô hình, chế độ Tự động)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 f"AI Workspace 6.11.30 và AI Platform 6.11.18 (nhánh main ngày {DATE}, sau khi hợp nhất PR #5 đến #12 và #14 "
                 "của iThunder-AI-OS, PR #6 đến #24 và #28 của ai-workspace; AI-TECH Center đã triển khai bản ngày 30/11/2026)")
    new_section(doc, "Những điểm mới trong bản 0.26", "Những điểm mới trong bản 0.27",
                "Bổ sung AI Gateway tự chọn mô hình LLM, chế độ Tự động Giai đoạn 1 (iThunder-AI-OS PR #14, ai-workspace PR #28), "
                "đã hợp nhất vào nhánh main, chưa triển khai. Các thay đổi và nơi mô tả:",
                "AI-TECH Center đã triển khai AI Platform (iThunder-AI-OS main 48e5f46)",
                "Mô hình On-Clouds theo vai trò; mô hình của Trợ lý AI theo hội thoại",
                [("Chế độ Tự động: phân loại câu hỏi, On-Premise trước, On-Clouds khi được quyền và có khuyến cáo, dữ liệu nội "
                  "bộ luôn On-Premise, mô hình dự phòng", "8.10, 5.6"),
                 ("Sổ AI Tokens: cột route_intent, thống kê theo loại câu hỏi", "8.9, B"),
                 ("Nâng cấp, biến MODEL_ROUTER_*, hồ sơ mô hình model_profiles.json, xử lý sự cố", "9.4, C, 11.3"),
                 ("API /api/models (auto), /api/chat/rag-stream (aimodel = auto), lộ trình", "A, 12.2")])

    # ---- 8.10 (trước tiêu đề 9)
    anchor = doc.heading("9. Vận hành").getprevious()
    h = clone_heading(doc, "8.9. Thống kê AI Tokens", anchor, "8.10. AI Gateway tự chọn mô hình (chế độ Tự động)")
    tpl = para(doc, "Ghi sổ: AnswerClock.finish ghi mỗi lượt")
    last = h
    for text in SECTION:
        last = doc.para_after(last, tpl, text)
    el, table = clone_table(doc, "COMM_ROLES, COMM_GROUP_ROLES", last, 2)
    doc.set_cell(table, 1, 0, CONFIG[0][0])
    doc.set_cell(table, 1, 1, CONFIG[0][1], code=False)
    r = 1
    for name, desc in CONFIG[1:]:
        r = doc.add_row(table, [name, desc], like=1, after=r)
    blank = blank_para(doc)

    gap = copy.deepcopy(blank)
    el.addnext(gap)
    doc.para_after(gap, tpl, AFTER)

    # ---- 5.6
    p = para(doc, "Định tuyến On-Premise / On-Clouds theo phân loại dữ liệu và cổng lọc")
    doc.set_para(p, "Câu hỏi gửi mô hình On-Clouds kèm các đoạn tri thức đi ra Internet, nên mô hình On-Clouds giữ quy tắc chỉ "
                    "dựa trên Kho Tri thức (mục 8.2). Chế độ Tự động [[ĐANG PHÁT TRIỂN]] (mục 8.10) chọn On-Premise hay "
                    "On-Clouds theo loại câu hỏi, chỉ chuyển On-Clouds khi vai trò được dùng và có khuyến cáo, và giữ câu trả "
                    "lời dùng tri thức nội bộ ở On-Premise. Phân loại dữ liệu theo mức mật và cổng lọc (ẩn danh, che dữ liệu) "
                    "vẫn là [[ĐỊNH HƯỚNG]].", note="5.6 định tuyến")

    # ---- 8.9
    p = para(doc, "Số liệu cũ: POST /api/system/ai-usage/backfill")
    doc.para_after(p, p, "Chế độ Tự động (mục 8.10): cột route_intent ghi loại câu hỏi AI Gateway nhận ra (rỗng khi người dùng "
                         "tự chọn mô hình; AI Platform tự thêm cột); thống kê trả thêm intents, tab AI Tokens có bảng Chế độ Tự "
                         "động: theo loại câu hỏi (số lượt, token theo nơi chạy).")

    # ---- 9.4
    box = doc.find("Nâng cấp lên bản ngày 30/11/2026", "tbl")
    doc.note_after(box, "Lưu ý", f"Nâng cấp lên bản ngày {DATE} (chế độ Tự động): AI Platform tự thêm cột route_intent vào "
                                 "iAIP_ai_usage ở lần khởi động đầu, không cần chạy script. Triển khai AI Platform trước, bản Web "
                                 "sau; bản Web cũ vẫn chạy, chỉ chưa có mục Tự động. Tùy chọn: chép model_profiles.json.example "
                                 "thành model_profiles.json để chỉnh điểm mô hình; đặt MODEL_ROUTER_DEFAULT_AUTO=true nếu muốn "
                                 "máy trạm chưa chọn mô hình dùng sẵn Tự động.", blank_template=blank_para(doc))

    # ---- 11.3
    t = doc.table("Không có mô hình trong danh sách")
    r = doc.find_row(t, "Ứng dụng 6.11.29 không có ô Trợ lý AI dùng")
    for row in [["Không thấy mục Tự động trong ô chọn mô hình", "AI Platform chưa có iThunder-AI-OS PR #14, bản Web chưa có "
                 "ai-workspace PR #28, hoặc MODEL_ROUTER_ENABLED=false", "Cập nhật AI Platform rồi bản Web; /api/models phải "
                 "trả auto.enabled = true"],
                ["Chế độ Tự động không bao giờ dùng mô hình On-Clouds", "Vai trò không thuộc AI_ONCLOUDS_ROLES; câu trả lời dùng "
                 "tri thức nội bộ; MODEL_ROUTER_ONCLOUDS=off; Tổ chức chưa có khóa API On-Clouds",
                 "Đúng nguyên tắc On-Premise trước. Xem nhãn Tự động, ghi chú dưới câu trả lời và nhật ký [Model Router] "
                 "(khuyến cáo, lý do không chuyển: role, policy, internal)"],
                ["Chế độ Tự động chọn mô hình chưa hợp lý", "Hồ sơ mô hình suy ra tự động chưa sát với mô hình của Tổ chức",
                 "Chỉnh điểm trong model_profiles.json (mục 8.10); auto = false để loại một mô hình"]]:
        r = doc.add_row(t, row, like=r, after=r)

    # ---- 12.2 Đợt 5
    t = doc.table("Cổng On-Clouds có lọc dữ liệu")
    r = doc.find_row(t, "Cổng On-Clouds có lọc dữ liệu")
    cell = t.cell(r, 2)._tc
    doc.replace_in(cell, "Cổng On-Clouds có lọc dữ liệu", "Đang phát triển: AI Gateway tự chọn mô hình theo câu hỏi (mục 8.10). "
                                                         "Còn lại: cổng On-Clouds có lọc dữ liệu")

    # ---- Phụ lục A
    t = doc.table("GET /api/models")
    r = doc.find_row(t, "GET /api/models")
    doc.set_cell(t, r, 1, "Mô hình trên các runtime, kèm location và allowed (theo vai trò); gồm mô hình On-Clouds của Tổ chức "
                          "(runtime cloud-<nhà cung cấp>). Mặc định chỉ mô hình được dùng; ?all=true trả cả mô hình bị ẩn. Kèm "
                          "auto (enabled, name, onclouds, default) của chế độ Tự động (mục 8.10)", code=False)
    t = doc.table("GET /api/chat/history, DELETE")
    rows = [i for i, row in enumerate(t.rows) if "rag-stream" in row.cells[0].text]
    if len(rows) != 1:
        raise SystemExit(f"rag-stream: {len(rows)} hàng")
    old = t.cell(rows[0], 1).text
    doc.set_cell(t, rows[0], 1, old.rstrip(". ") + "; aimodel = auto: AI Gateway chọn mô hình, lý do trong meta.route (mục 8.10)",
                 code=False)

    # ---- Phụ lục B
    t = doc.table("Sổ AI Tokens: mỗi lượt mô hình trả lời (người dùng, mô hình")
    r = doc.find_row(t, "Sổ AI Tokens: mỗi lượt mô hình trả lời (người dùng, mô hình")
    doc.set_cell(t, r, 1, "Sổ AI Tokens: mỗi lượt mô hình trả lời (người dùng, mô hình, nơi chạy, số token; route_intent: loại "
                          "câu hỏi ở chế độ Tự động)", code=False)

    # ---- Phụ lục C
    t = doc.table("AI_USAGE_ENABLED, AI_USAGE_TIMEZONE")
    r = doc.find_row(t, "AI_USAGE_ENABLED, AI_USAGE_TIMEZONE")
    doc.add_row(t, ["Chế độ Tự động", "MODEL_ROUTER_ENABLED, MODEL_ROUTER_DEFAULT_AUTO, MODEL_ROUTER_ONCLOUDS, "
                    "MODEL_ROUTER_CLOUD_GAIN, MODEL_ROUTER_INTERNAL_ONPREM, MODEL_ROUTER_MODE, MODEL_ROUTER_PROFILES_FILE (mục 8.10)"],
                like=r, after=r)
    t = doc.table("Mặc định 30 ngày (theo ngày)")
    r = doc.find_row(t, "Mặc định 30 ngày (theo ngày)")
    doc.add_row(t, ["Chế độ Tự động", "Đệm danh sách mô hình đang nạp 10 giây; một lần dự phòng mỗi câu hỏi; model_profiles.json "
                    "đọc lại sau tối đa 5 giây"], like=r, after=r)

    # ---- Phụ lục G
    p = para(doc, "Mã nguồn ai-platform (AI Platform 6.11.18), ai-work")
    doc.replace_in(p, "nhánh main ngày 30/11/2026", f"nhánh main ngày {DATE}")
    doc.replace_in(p, "AI Workspace 6.11.30 (PR #24)", "AI Workspace 6.11.30 (PR #24), AI Gateway tự chọn mô hình "
                                                       "(iThunder-AI-OS PR #14, ai-workspace PR #28)")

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
