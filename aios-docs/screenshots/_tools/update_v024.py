# -*- coding: utf-8 -*-
"""TL2 bản 0.24 (29/11/2026): mô hình On-Clouds theo vai trò, mô hình của Trợ lý AI theo hội thoại (iThunder-AI-OS PR #10,
ai-workspace PR #20), cỡ chữ trên ứng dụng Windows, bộ phát hành 6.11.29 (ai-workspace PR #21).
- Trang bìa; mục "Những điểm mới trong bản 0.24"; 4.3, 4.5, 4.6, 5.6, 8.1, 8.6 (chụp lại Ảnh màn hình 5), 11.3, Phụ lục A, C, G.
Đầu vào: TL2 bản 0.23 ĐÃ điền mục lục. Đầu ra: bản 0.24 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v024.py <TL2_v023.docx> <thư mục ra>"""
import copy
import os
import sys

import docx
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import new_section, replace_picture, set_caption, unfill_toc  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
DATE, OLD, VER = "29/11/2026", "6.11.23", "6.11.29"
SHOT_COMM = os.path.join(HERE, "..", "tl1_08_comm.png")


def sub_all(doc, el, old, new, at_least=1):
    """Thay old bằng new trong mọi w:t của phần tử el."""
    n = 0
    for t in el.iter(qn("w:t")):
        if t.text and old in t.text:
            n += t.text.count(old)
            t.text = t.text.replace(old, new)
    assert n >= at_least, (old, n)
    doc.changes.append(f"Thay {old} -> {new} ({n})")


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.24, bản dự thảo ngày {DATE} (cập nhật bản 0.23: mô hình On-Clouds theo vai trò, mô hình của Trợ lý AI theo hội thoại, "
                 f"cỡ chữ trên ứng dụng Windows, bộ phát hành {VER})")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 f"AI Workspace {VER} và AI Platform 6.11.18 (nhánh main ngày {DATE}, sau khi hợp nhất PR #5 đến #10 của iThunder-AI-OS và "
                 "PR #6 đến #21 của ai-workspace)")
    new_section(doc, "Những điểm mới trong bản 0.23", "Những điểm mới trong bản 0.24",
                "Bổ sung quy tắc mô hình theo vai trò, mô hình của Trợ lý AI theo hội thoại (iThunder-AI-OS PR #10, ai-workspace PR #20) "
                f"và bộ phát hành ứng dụng {VER} (ai-workspace PR #21). Các thay đổi và nơi mô tả:",
                "Bổ sung thông báo khuyến nghị cài ứng dụng trước trang Đăng nhập của bản Web",
                "Thông báo trên bản Web: khi nào hiện, dẫn tới đâu",
                [("Mô hình On-Clouds theo vai trò (AI_ONCLOUDS_ROLES): /api/models lọc theo vai trò, rag-stream từ chối", "5.6, 8.1, A.2, C"),
                 ("Trợ lý AI dùng mô hình lưu theo hội thoại, theo vai trò cao nhất của các thành viên; mọi thành viên đổi được", "8.6, A.4"),
                 (f"Cỡ chữ trên ứng dụng Windows; bộ phát hành {VER} trên GitHub Releases, kết quả kiểm tra", "4.5, 4.6"),
                 ("Thứ tự triển khai; xử lý sự cố", "4.3, 11.3")])

    # ---- 4.3
    p = doc.find("Thứ tự triển khai: cập nhật AI Platform có khóa thiết bị (iThunder-AI-OS PR #9)", "p")
    doc.para_after(p, p, "Từ iThunder-AI-OS PR #10 / ai-workspace PR #20: triển khai AI Platform và bản Web cùng lúc. AI Platform mới bỏ qua "
                         "mô hình máy trạm cũ gửi kèm tin nhắn @ai (Trợ lý AI dùng mô hình của hội thoại, mặc định AI_SERVER_DEFAULT_MODEL), "
                         "và vai trò ngoài AI_ONCLOUDS_ROLES không còn dùng được mô hình On-Clouds trong AI Chat/Work: nên báo trước cho người "
                         "dùng. Bản Web mới với AI Platform cũ: ô Trợ lý AI dùng ẩn đi, @ai dùng mô hình của AI Chat/Work như trước.")

    # ---- 4.5
    t = doc.table(f"Cài bộ cài Windows hoặc APK {OLD} từ trang phát hành")
    r = doc.find_row(t, f"Cài bộ cài Windows hoặc APK {OLD}")
    sub_all(doc, t._tbl.findall(qn("w:tr"))[r], OLD, VER)
    doc.add_row(t, ["Mô hình theo vai trò", "Đăng nhập bằng tài khoản Đối tác: mở AI Chat/Work; mở Trao đổi trực tuyến, nhóm chỉ có Đối "
                    "tác, Thực tập, rồi nhóm có một Nhân viên; xem ô Trợ lý AI dùng",
                    "AI Chat/Work không có mô hình ☁ On-Clouds; nhóm thứ nhất chỉ có mô hình On-Premises, nhóm thứ hai có cả On-Clouds; "
                    "câu trả lời @ai ghi đúng mô hình đã chọn"], like=r, after=r)

    # ---- 4.6
    sub_all(doc, doc.find(f"Bản thử nghiệm {OLD} cho Windows và Android được build", "p"), OLD, VER)
    p = doc.find(f"Phiên bản lấy theo package.json ({OLD}", "p")
    sub_all(doc, p, OLD, VER)
    sub_all(doc, p, "61123", "61129")
    p = doc.find(f"GitHub Releases: bản {OLD} được đăng tại", "p")
    sub_all(doc, p, OLD, VER, at_least=2)
    p = doc.find("Cùng mã nguồn ai-work được đóng gói thành ứng dụng máy trạm", "p")
    doc.para_after(p, p, "**Cỡ chữ** [[ĐANG PHÁT TRIỂN]] (từ 6.11.29, chỉ ứng dụng Windows): biến CSS --font-scale trên <html> nhân các cỡ "
                         "text-xs … text-4xl, text-[9px] … text-[15px] và prose (src/index.css), khung và biểu tượng giữ nguyên; phím Ctrl "
                         "Shift + / - / 0. **Cỡ hiển thị** phóng cả giao diện bằng Webview.setZoom (quyền core:webview:allow-set-webview-zoom), "
                         "phím Ctrl + / - / 0. Hai nút (src/components/ZoomControl.jsx) ở cuối thanh bên trái của AI Chat/Work và trong Trao đổi "
                         "trực tuyến; mức chọn lưu trong localStorage (tara_font_scale, tara_zoom). Cỡ chữ viết thẳng mới trong giao diện phải "
                         "thêm vào src/index.css. Bản Web dùng phóng to của trình duyệt; Android theo cỡ chữ hệ thống (WebView textZoom).")
    box = doc.find("(dùng đúng tệp đã kiểm tra)", "tbl")
    p = [x for x in box.iter(qn("w:p")) if "dùng đúng tệp" in doc.text_of(x)][0]
    base = copy.deepcopy(p.findall(qn("w:r"))[-1].find(qn("w:rPr")))
    tmp = docx.oxml.OxmlElement("w:p")
    doc._fill(tmp, f" Ngày {DATE}, bộ phát hành {VER} (build từ ai-workspace 9719254 bằng npm run release, đóng gói kèm TL1 từ đúng tệp "
                         "đã kiểm tra): ứng dụng Windows chạy trên Windows 11 với thư mục dữ liệu WebView2 riêng, điều khiển qua CDP: trang Đăng "
                         "nhập mở đúng, Ctrl Shift + đưa cỡ chữ lên 120% (chữ 12px thành 14,4px), Ctrl Shift 0 về 100%, Ctrl + vẫn phóng cả giao "
                         "diện. APK: versionCode 61129, cùng chứng thư 394558b8…; chưa cài trên máy ảo, điện thoại thật. Ô Trợ lý AI dùng và quy "
                         "tắc theo vai trò kiểm tra trong Chromium với AI Gateway giả lập (router Trao đổi trực tuyến thật).", base)
    for r in tmp.findall(qn("w:r")):
        p.append(r)
    doc.changes.append(f"4.6: kết quả kiểm tra {VER}")

    # ---- 5.6
    p = doc.find("(CLOUD_AI_ADMIN_ROLES, mặc định admin) nhập khóa ở Giám sát Hệ thống", "p")
    doc.para_after(p, p, "**Mô hình On-Clouds theo vai trò** [[ĐANG PHÁT TRIỂN]] (iThunder-AI-OS PR #10): chỉ các vai trò trong "
                         "AI_ONCLOUDS_ROLES (mặc định admin, manager, active, member, tức từ Nhân viên trở lên theo priority của ROLE_CATALOG) "
                         "dùng được mô hình có location onclouds, kể cả mô hình -cloud của Ollama; mô hình On-Premise thì mọi vai trò. AI "
                         "Chat/Work xét vai trò của người hỏi (Config.ai_model_allowed); Trợ lý AI trong Trao đổi trực tuyến xét vai trò cao nhất "
                         "trong các thành viên (Config.top_role, mục 8.6). Không có giao diện quản trị cho tham số này: sửa .env rồi khởi động "
                         "lại AI Platform.")

    # ---- 8.1
    p = doc.find("Mỗi mô hình trong /api/models kèm location (onpremise / onclouds)", "p")
    doc.para_after(p, p, "Mỗi mô hình kèm cờ allowed theo vai trò người gọi (mục 5.6); mặc định /api/models chỉ trả mô hình được dùng, "
                         "?all=true trả cả mô hình bị ẩn (Trao đổi trực tuyến lọc theo vai trò cao nhất của hội thoại). /api/chat/rag-stream "
                         "trả 403 khi mô hình không được phép, kể cả từ máy trạm cũ (ai_server.model_refusal).")

    # ---- 8.6
    p = doc.find("Kích hoạt khi hội thoại loại assistant hoặc tin có @ai.", "p")
    doc.para_after(p, p, "**Mô hình của Trợ lý AI** [[ĐANG PHÁT TRIỂN]] (iThunder-AI-OS PR #10, ai-workspace PR #20) lưu theo hội thoại "
                         "(metadata.model, metadata.runtime), độc lập với mô hình của AI Chat/Work; aimodel / runtime máy trạm gửi kèm tin nhắn "
                         "bị bỏ qua, chưa chọn thì dùng AI_SERVER_DEFAULT_MODEL. Mọi thành viên đổi được bằng PATCH /api/comm/conversations/{id} "
                         "(model, runtime; \"\" là về mặc định; nhật ký comm.conversation.model); đổi tên, Kho vẫn chỉ người quản lý nhóm. Danh "
                         "sách chọn được theo vai trò cao nhất của các thành viên, đọc lại trên OpenLDAP: chi tiết hội thoại trả trường ai (role, "
                         "role_label, onclouds, model, runtime, default_model). AI Platform kiểm tra khi lưu (hub.check_model) và khi trả lời; "
                         "thành viên quyền cao rời nhóm thì Trợ lý AI từ chối (AssistantRefused), lý do gửi cả nhóm trong ai_done.error.")
    cap = replace_picture(doc, "Trợ lý AI trả lời @ai trong hội thoại nhóm, kèm mô hình", SHOT_COMM)
    set_caption(doc, cap, "Trợ lý AI trả lời @ai trong hội thoại nhóm, kèm mô hình, vị trí On-Premises, thời gian, số token; câu hỏi và câu "
                          "trả lời có nút Sao chép, Lưu DOCX; ô Trợ lý AI dùng (mô hình của hội thoại) dưới ô soạn tin")

    # ---- 11.3
    t = doc.table("Không có mô hình trong danh sách")
    r = doc.find_row(t, "Không có mô hình trong danh sách")
    for row in [["Người dùng không thấy mô hình On-Clouds", "Vai trò không thuộc AI_ONCLOUDS_ROLES (mặc định admin, manager, active, member)",
                 "Kiểm tra vai trò trên OpenLDAP; đổi AI_ONCLOUDS_ROLES trong .env rồi khởi động lại (mục 5.6)"],
                ["@ai báo vai trò cao nhất không được dùng mô hình On-Clouds", "Thành viên quyền cao đã rời nhóm, mô hình của hội thoại vẫn là "
                 "On-Clouds", "Thành viên chọn mô hình khác ở ô Trợ lý AI dùng (mục 8.6)"],
                [f"Ứng dụng {VER} không có ô Trợ lý AI dùng", "AI Platform chưa có iThunder-AI-OS PR #10 (chi tiết hội thoại thiếu trường ai)",
                 "Cập nhật AI Platform; trước đó @ai dùng mô hình của AI Chat/Work như cũ (mục 4.3)"]]:
        r = doc.add_row(t, row, like=r, after=r)

    # ---- Phụ lục A
    t = doc.table("POST /api/chat/rag-stream")
    r = doc.find_row(t, "POST /api/chat/rag-stream")
    doc.set_cell(t, r, 1, "Hỏi đáp, trả SSE. Thân JSON: thread_id, domain, domains, aimodel, runtime, prompt, use_tools. Dòng choices (nội "
                          "dung) và meta (start, end). Mô hình On-Clouds ngoài AI_ONCLOUDS_ROLES: 403", code=False)
    t = doc.table("GET /api/models")
    r = doc.find_row(t, "GET /api/models")
    doc.set_cell(t, r, 1, "Mô hình trên các runtime, kèm location và allowed (theo vai trò); gồm mô hình On-Clouds của Tổ chức (runtime "
                          "cloud-<nhà cung cấp>). Mặc định chỉ mô hình được dùng; ?all=true trả cả mô hình bị ẩn", code=False)
    r = doc.find_row(t, "/api/comm/*, WS /ws/comm")
    doc.set_cell(t, r, 1, "Hội thoại, tin nhắn, thành viên, tệp, tìm người, gọi thoại / video; kênh thời gian thực (ai_start, ai_meta, "
                          "ai_delta, ai_done). PATCH /api/comm/conversations/{id} nhận model, runtime của Trợ lý AI (mọi thành viên)", code=False)

    # ---- Phụ lục C (biến .env)
    t = doc.table("CLOUD_AI_ADMIN_ROLES, CLOUD_AI_TIMEOUT, CLOUD_AI_MAX_TOKENS")
    r = doc.find_row(t, "CLOUD_AI_ADMIN_ROLES, CLOUD_AI_TIMEOUT")
    row = t._tbl.findall(qn("w:tr"))[r]
    sub_all(doc, row, "CLOUD_AI_ADMIN_ROLES, CLOUD_AI_TIMEOUT", "CLOUD_AI_ADMIN_ROLES, AI_ONCLOUDS_ROLES (vai trò dùng được mô hình On-Clouds), "
                                                               "CLOUD_AI_TIMEOUT")

    # ---- Phụ lục G
    t = doc.table("Căn cứ chính của nội dung hiện trạng")
    r = doc.find_row(t, "Căn cứ chính của nội dung hiện trạng")
    old = t.cell(r, 0).text
    new = old.replace("nhánh main ngày 24/11/2026", f"nhánh main ngày {DATE}").replace(f"ứng dụng {OLD}", f"ứng dụng {VER}").replace(
        "trên bản Web (ai-workspace PR #19)",
        "trên bản Web (ai-workspace PR #19), mô hình On-Clouds theo vai trò và mô hình của Trợ lý AI theo hội thoại (iThunder-AI-OS PR #10, "
        f"ai-workspace PR #20), cỡ chữ trên ứng dụng Windows (PR #20), AI Workspace {VER} (PR #21)")
    assert DATE in new and "PR #21" in new and f"ứng dụng {VER}" in new, new
    doc.set_cell(t, r, 0, new, code=False)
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
