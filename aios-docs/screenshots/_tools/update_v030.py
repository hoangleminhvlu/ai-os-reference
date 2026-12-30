# -*- coding: utf-8 -*-
"""TL2 bản 0.30 (09/12/2026): AI Workspace 6.12.9 và gói triển khai dùng chung (AI Platform iThunder-AI-OS main c6a5060, Web
ai-workspace main 8e47a30), đã triển khai tại AI-TECH Center và các Tổ chức ngày 09/12/2026.
- Bản Web đóng mặc định, mở lại bằng WEB_APP_ACCESS trong index.html (ai-workspace PR #32); ứng dụng tự nhập địa chỉ AI Gateway,
  bỏ DEFAULT_GATEWAY_URL, KNOWN_GATEWAYS (PR #33, #34); một ứng dụng cho Doanh nghiệp và Giáo dục (EDITION, TL3);
  PostgreSQL 19 trong idc_init_aiplatform.sh (iThunder-AI-OS PR #15); config.js mặc định (ai-workspace PR #35).
- Trang bìa; "Những điểm mới trong bản 0.30"; 2.4 (+ Ảnh màn hình 1); 3.3; 4.3; 4.5; 4.6 (nhãn ứng dụng ĐÃ CÓ); 9.4 (gói
  triển khai); 11.3; Phụ lục C; Phụ lục G (nguồn).
Đầu vào: TL2 bản 0.29 ĐÃ điền mục lục. Đầu ra: bản 0.30 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v030.py <TL2_v029.docx> <thư mục ra>"""
import copy
import os
import sys

from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, new_section, set_caption, unfill_toc  # noqa: E402
from update_tl1_v016 import replace_picture_fit  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
SHOTS = os.path.dirname(HERE)
DATE, VER, OLD = "09/12/2026", "6.12.9", "6.12.6"


def para(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def flip(doc, el, old="ĐANG PHÁT TRIỂN", new="ĐÃ CÓ", note=""):
    """Đổi run nhãn old đầu tiên trong phần tử el (đoạn hoặc hàng bảng) sang nhãn new."""
    r = [r for r in el.iter(qn("w:r")) if doc.text_of(r).strip() == old][0]
    for x in list(r):
        r.remove(x)
    r.append(copy.deepcopy(doc.label_rpr[new]))
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = f" {new} "
    r.append(t)
    doc.changes.append(f"Nhãn {old} -> {new}: {note or doc.text_of(el)[:50]}")


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.30, bản dự thảo ngày {DATE} (cập nhật bản 0.29: AI Workspace {VER}, bản Web đóng, gói triển khai dùng chung)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 f"AI Workspace {VER} và AI Platform nhánh main ngày {DATE} (iThunder-AI-OS c6a5060, sau PR #13 Bản Giáo dục và "
                 "PR #15; ai-workspace 8e47a30, sau PR #27, #30 đến #35); AI-TECH Center và các Tổ chức đã triển khai ngày "
                 f"{DATE} bằng gói triển khai dùng chung (mục 9.4)")

    new_section(doc, "Những điểm mới trong bản 0.29", "Những điểm mới trong bản 0.30",
                f"AI-TECH Center và các Tổ chức đã triển khai AI Platform (iThunder-AI-OS main c6a5060) và bản Web (ai-workspace "
                f"main 8e47a30) ngày {DATE} bằng gói triển khai dùng chung. Bản Web đóng mặc định; người dùng đăng nhập bằng ứng "
                f"dụng Windows, Android {VER}, nay ghi nhãn [[ĐÃ CÓ]]:",
                "So với bản 0.28, mục 4.6 ghi kết quả kiểm tra bộ phát hành 6.12.6",
                "Kết quả kiểm tra bộ phát hành 6.12.6: bộ cài Windows",
                [("Bản Web đóng mặc định, mở lại cho từng Tổ chức bằng WEB_APP_ACCESS trong index.html", "2.4, 4.3, 4.5"),
                 (f"Ứng dụng {VER}: người dùng tự nhập địa chỉ AI Gateway, bỏ DEFAULT_GATEWAY_URL, KNOWN_GATEWAYS; một ứng "
                  "dụng cho Doanh nghiệp và Giáo dục", "2.4, 4.6"),
                 ("Gói triển khai dùng chung (check, apply, rollback; nhận bản đang chạy, giữ .env và index.html của Tổ chức)",
                  "9.4"),
                 ("PostgreSQL 19 cho máy cài mới (idc_init_aiplatform.sh)", "3.3, 9.5")])

    # ---- 2.4
    p = para(doc, "Lần đầu mở, ứng dụng kết nối DEFAULT_GATEWAY_URL")
    doc.set_para(p,
                 "Ứng dụng máy trạm không có tên miền của Tổ chức: AI Workspace mở tại http://localhost khi phát triển, ứng "
                 "dụng Windows có nguồn http://tauri.localhost, Android http://localhost, iOS capacitor://localhost; "
                 f"CLIENT_APP_ORIGINS cho phép các nguồn này gọi API. Từ bản {VER} ứng dụng không có danh sách Tổ chức hay AI "
                 "Gateway sẵn (bỏ DEFAULT_GATEWAY_URL, KNOWN_GATEWAYS): lần đầu mở, trang Đăng nhập chỉ có ô nhập địa chỉ AI "
                 "Gateway do Quản trị viên của Tổ chức cung cấp (https://<tên miền> hoặc http://<địa chỉ IP>:<cổng> trong mạng "
                 "nội bộ), ô che ký tự, chặn sao chép; ứng dụng gọi /api/org/info (chờ tối đa 8 giây) để hiện khung Tổ chức. "
                 "Địa chỉ chỉ được ghi nhớ (localStorage tara_gateway) sau khi đăng nhập thành công: FaceID xong trên thiết bị "
                 "đã được chấp nhận, hoặc PassCode trong thời hạn PassTime (Backend không yêu cầu FaceID, kể cả thiết bị mới). "
                 "Đổi Tổ chức bằng nút **Nhập địa chỉ AI Gateway khác**. AI Gateway qua Internet bắt buộc https.",
                 note="2.4: ứng dụng tự nhập địa chỉ AI Gateway")
    p = para(doc, "Bản Web (clientKind = web) hiện thông báo Nên dùng ứng dụng AI Workspace")
    doc.set_para(p,
                 "Bản Web (clientKind = web) **đóng mặc định** (ai-workspace PR #32): trình duyệt ở mọi đường dẫn chỉ thấy "
                 "trang giới thiệu iThunder AI OS (src/auth/WebPortal.jsx) với nút tải Desktop App, Mobile App (RELEASE_URL), "
                 "địa chỉ AI Gateway của Tổ chức kèm nút Sao chép (chỉ gọi /api/org/info), liên kết TL1 PDF, TL2, TL3 và Wiki; "
                 "không tải mã trang làm việc, không mở /ws/comm. Ghi WEB_APP_ACCESS: true trong window.TARA_CONFIG của "
                 "index.html trên máy chủ Web để mở lại cho riêng Tổ chức đó (mục 4.3). Khi mở lại, bản Web hiện thông báo "
                 "Nên dùng ứng dụng AI Workspace trước trang Đăng nhập (ai-workspace PR #19), một lần mỗi thẻ trình duyệt "
                 "(sessionStorage, khóa tara_web_notice), nút Tiếp tục bằng Web App; GATEWAY_NETWORK=internet vẫn cho chọn "
                 "Tổ chức khác theo ORG_DIRECTORY_FILE. Việc đóng chỉ ở giao diện: AI Platform vẫn nhận yêu cầu từ trình duyệt.",
                 note="2.4: bản Web đóng")
    cap = replace_picture_fit(doc, "Ảnh màn hình 1. ", os.path.join(SHOTS, "tl1_31_app_windows_login.png"))
    set_caption(doc, cap, f"Trang Đăng nhập của ứng dụng Windows {VER} lần đầu mở: chỉ có ô nhập địa chỉ AI Gateway của Tổ "
                          "chức (AI Gateway giả lập)")

    # ---- 3.3
    t = doc.table("Môi trường rà soát: PostgreSQL 18.6")
    r = doc.find_row(t, "Môi trường rà soát: PostgreSQL 18.6")
    doc.set_cell(t, r, 2, "Môi trường rà soát: PostgreSQL 19.0, Python 3.14, Node 24", code=False)
    r = doc.find_row(t, "Bản 16 hoặc 18 kèm pgvector")
    doc.set_cell(t, r, 1, "Bản 16, 18 hoặc 19 kèm pgvector", code=False)
    doc.set_cell(t, r, 2, "Dùng gói pgvector đúng phiên bản; idc_init_aiplatform.sh tạo cụm postgresql@19-main cho máy cài mới",
                 code=False)

    # ---- 4.3
    t = doc.find("DEFAULT_GATEWAY_URL, KNOWN_GATEWAYS: AI Gateway gợi ý", "tbl")
    from docx.table import Table
    doc.set_code(Table(t, doc.d), [
        "cd ai-work",
        "npm ci",
        "# index.html: API_GATEWAY_URL để trống = AI Gateway là chính tên miền đang mở AI Workspace (một bản build cho mọi Tổ chức)",
        "#             WEB_APP_ACCESS: true = mở bản Web trên trình duyệt (mặc định đóng, chỉ có trang giới thiệu)",
        "# public/config.js: DEFAULT_MODEL, MODEL_LIST (mô tả thêm), giữ bản riêng của Tổ chức khi triển khai lại",
        "npm run build",
        "# Sao chép dist/ lên máy chủ web của AI Workspace (hoặc dùng gói triển khai, mục 9.4)",
        "npm run dev    # phát triển: /api, /ws chuyển về VITE_DEV_GATEWAY (mặc định http://localhost:8088)"])
    p = para(doc, "Thông báo khuyến nghị cài ứng dụng nằm sẵn trong bản build, không có biến cấu hình.")
    doc.set_para(p,
                 "Bản Web đóng mặc định: không cần build riêng. Mở lại cho một Tổ chức (ví dụ trong thời gian đăng ký học phần) "
                 "bằng cách thêm WEB_APP_ACCESS: true vào window.TARA_CONFIG trong index.html trên máy chủ Web của Tổ chức đó "
                 "(gói triển khai: WEB_APP=open, mục 9.4); xóa dòng này để đóng lại. Không ảnh hưởng Desktop App, Mobile App. "
                 "Địa chỉ tải ứng dụng và tài liệu là hằng số RELEASE_URL (https://github.com/hoangleminhvlu/ai-workspace/"
                 "releases/latest), GUIDE_URL, DOCS_URL, TL1_PDF_URL trong src/auth/appDownload.js; nút tải mở trang phát hành "
                 "mới nhất nên không phải build lại Web khi có bản ứng dụng mới.", note="4.3: WEB_APP_ACCESS")

    # ---- 4.5
    t = doc.table("Cài bộ cài Windows hoặc APK 6.12.6 từ trang phát hành")
    r = doc.find_row(t, "Cài bộ cài Windows hoặc APK 6.12.6 từ trang phát hành")
    doc.set_cell(t, r, 1, f"Cài bộ cài Windows hoặc APK {VER} từ trang phát hành, nhập địa chỉ AI Gateway của Tổ chức",
                 code=False)
    doc.set_cell(t, r, 2, "Khung Tổ chức hiện đúng; thiết bị mới nhận được mã qua Email, đăng ký và đăng nhập được; mở lại ứng "
                          "dụng vào thẳng Tổ chức đã nhớ", code=False)
    r = doc.find_row(t, "Mở AI Workspace bằng trình duyệt trong thẻ mới (chưa đăng nhập); bấm nút tải")
    doc.set_cell(t, r, 0, "Bản Web", code=False)
    doc.set_cell(t, r, 1, "Mở AI Workspace bằng trình duyệt trong thẻ mới; nếu Tổ chức mở lại bản Web (WEB_APP_ACCESS), bấm "
                          "Tiếp tục bằng Web App", code=False)
    doc.set_cell(t, r, 2, "Đóng: chỉ có trang giới thiệu, nút tải mở trang phát hành, địa chỉ AI Gateway đúng. Mở lại: thông báo "
                          "khuyến nghị rồi trang Đăng nhập", code=False)

    # ---- 4.6
    p = para(doc, "Cùng mã nguồn ai-work được đóng gói thành ứng dụng máy trạm")
    flip(doc, p, note="4.6: ứng dụng máy trạm")
    doc.replace_in(p, f"Bản thử nghiệm {OLD} cho Windows và Android", f"Bản {VER} cho Windows và Android")
    flip(doc, para(doc, "(từ 6.11.29, chỉ ứng dụng Windows): biến CSS --font-scale"), note="4.6: Cỡ chữ")
    t = doc.table("Biên dịch chéo trong WSL bằng cargo-xwin")
    for needle in ("Biên dịch chéo trong WSL bằng cargo-xwin", "JDK 21, Android SDK 36 trong WSL"):
        flip(doc, t.rows[doc.find_row(t, needle)]._tr, note=f"4.6: {needle[:30]}")
    p = para(doc, "Phiên bản lấy theo package.json (6.12.6")
    doc.replace_in(p, f"({OLD}, theo quy ước", f"({VER}, theo quy ước")
    doc.replace_in(p, "(61206)", "(61209)")
    p = para(doc, "DEFAULT_GATEWAY_URL (mặc định AI-TECH Center), KNOWN_GATEWAYS trong index.html được đóng gói")
    doc.set_para(p,
                 f"Từ {VER}, ứng dụng không còn DEFAULT_GATEWAY_URL, KNOWN_GATEWAYS: index.html đóng gói vào ứng dụng chỉ có "
                 "API_GATEWAY_URL, WS_GATEWAY_URL để trống, nên không có địa chỉ AI Gateway nào trong bộ cài phát hành công khai. "
                 "Người dùng nhập địa chỉ do Quản trị viên cung cấp (mục 2.4); cài đè từ bản cũ vẫn giữ AI Gateway đã ghi nhớ. "
                 "Một ứng dụng dùng chung cho Doanh nghiệp và Giáo dục: mục Lớp Học phần chỉ hiện khi AI Gateway bật EDITION=edu "
                 "(TL3).", note="4.6: bỏ KNOWN_GATEWAYS")
    p = para(doc, "GitHub Releases: bản 6.12.6 được đăng tại")
    doc.replace_in(p, f"bản {OLD} được đăng tại", f"bản {VER} được đăng tại")
    doc.replace_in(p, f"(thẻ v{OLD}, đánh dấu Latest, ghi rõ bản dùng thử)", f"(thẻ v{VER}, đánh dấu Latest)")
    box = doc.find("Đã kiểm tra ngày 21/11/2026 với bộ phát hành 6.11.21", "tbl")
    last = "Chưa kiểm tra đăng nhập tài khoản thật, camera, gọi thoại / video, điện thoại thật."
    doc.replace_in(box, last, last + (
        " Ngày 08/12/2026, bộ phát hành 6.12.9 (release.sh --windows / --android từ ai-workspace 302e9d9, versionCode 61209, "
        "cùng chứng thư 394558b8…; hai ZIP đóng gói lại kèm TL1 0.31 rồi 0.32 ngày 09/12/2026, bộ cài và APK giữ nguyên): exe "
        "chạy trên Windows 11 với thư mục dữ liệu WebView2 riêng, điều khiển qua CDP, AI Gateway giả lập: lần đầu chỉ có ô nhập "
        "địa chỉ; Kết nối chưa ghi nhớ; REQUIRE_FACEID chưa ghi nhớ; PassCode trong PassTime ghi nhớ tara_gateway; mở lại vào "
        "thẳng Tổ chức đã nhớ; nút Nhập địa chỉ AI Gateway khác. APK không còn KNOWN_GATEWAYS. Từ ngày 09/12/2026, người dùng "
        "AI-TECH Center và các Tổ chức đăng nhập bằng ứng dụng 6.12.9 với AI Gateway thật, không ghi nhận lỗi; bộ cài Windows "
        "vẫn chưa ký số."), note="4.6: kết quả 6.12.9")

    # ---- 9.4
    box = doc.find("Nâng cấp lên bản ngày 06/12/2026 (chế độ Tự động)", "tbl")
    nxt = doc.note_after(box, "Lưu ý",
                         f"Nâng cấp lên bản ngày {DATE} (AI Workspace {VER}, bản Web đóng): dùng **gói triển khai dùng chung** "
                         "cho mọi Tổ chức, gồm gói AI Platform (iThunder-AI-OS c6a5060, 44 tệp) và gói Web (ai-workspace 8e47a30, "
                         "index.html và assets/). Chạy AI Platform trước, Web sau; cả hai qua SSH bằng khóa, mỗi lệnh có ORGID bắt "
                         "buộc (gói dừng, không ghi gì nếu .env hoặc /api/org/info báo Tổ chức khác). AI Platform: **check** (chỉ "
                         "đọc: nhận bản đang chạy 48e5f46, 4b9af6e hoặc 52eabe7 theo SHA-256 từng tệp, dừng nếu tệp bị sửa tay; "
                         "thư viện; quyền chủ bảng iAIP_ai_usage, iAIP_edu_*), **apply** (sao lưu tệp và .env vào "
                         ".backup-c6a5060-<giờ>, chép, khởi động lại bằng idc_aiplatform_start.sh, kiểm tra model_router, "
                         "/api/models, với EDITION=edu thêm /api/edu/terms; lỗi thì tự quay lui), **rollback**. Gói không sửa .env: "
                         "EDITION giữ nguyên (mã Bản Giáo dục có sẵn nhưng chỉ chạy khi EDITION=edu); không chạy "
                         "idc_init_aiplatform.sh. Bản 52eabe7 có mã chạy giống c6a5060 nên gói báo không cần triển khai. Web: "
                         "**locate**, **check**, **apply**, **rollback** với WEBROOT, PUBLIC (địa chỉ Web công khai): index.html "
                         "mới giữ API_GATEWAY_URL, WS_GATEWAY_URL của bản đang chạy, bỏ DEFAULT_GATEWAY_URL, KNOWN_GATEWAYS; "
                         "config.js, ảnh, /static/ giữ nguyên, không xóa tệp; assets/ chép trước, index.html đổi tên nguyên tử sau "
                         "cùng; sau khi chép đối chiếu từng tệp qua PUBLIC, sai thì tự quay lui. Bản Web đóng mặc định; WEB_APP=open "
                         "ghi WEB_APP_ACCESS: true (chạy lại không có WEB_APP=open để đóng). AI-TECH Center và các Tổ chức đã "
                         f"triển khai ngày {DATE}, không ghi nhận lỗi; Khoa CNTT (Bản Giáo dục) mở lại bản Web trong thời gian "
                         "đăng ký học phần. Ứng dụng Windows, Android cần bản 6.12.9 để nhập địa chỉ AI Gateway.",
                         blank_template=blank_para(doc))

    # ---- 9.5
    p = para(doc, "Tạo CSDL riêng (DB_NAME), thư mục CLOUDDIR/<ORGID>, tệp .env riêng.")
    doc.replace_in(p, "), thư mục ", "; máy mới: PostgreSQL 19 theo idc_init_aiplatform.sh), thư mục ")
    doc.replace_in(p, " riêng.", " riêng (EDITION=edu cho Bản Giáo dục, TL3).")

    # ---- 11.3
    t = doc.table("Không có mô hình trong danh sách")
    r = doc.find_row(t, "Không thấy mục Tự động trong ô chọn mô hình")
    for row in [["Mở AI Workspace bằng trình duyệt chỉ thấy trang giới thiệu, không có ô PassCode",
                 "Bản Web đóng mặc định từ ai-workspace PR #32",
                 "Hướng dẫn người dùng cài ứng dụng; khi cần, ghi WEB_APP_ACCESS: true trong index.html của Tổ chức (mục 4.3)"],
                [f"Người dùng không thấy ô Chọn Tổ chức trên ứng dụng {VER}",
                 "Ứng dụng không còn danh sách Tổ chức (ai-workspace PR #33)",
                 "Cung cấp địa chỉ AI Gateway (trang giới thiệu của bản Web có nút Sao chép); người dùng nhập ở lần đầu mở"],
                ["Gói triển khai báo KHÔNG RÕ bản đang chạy", "Tệp trên máy chủ đã sửa tay hoặc bản không nằm trong danh sách",
                 "Đối chiếu tệp được in ra với kho mã nguồn; đưa về bản đã ghi nhận hoặc triển khai thủ công theo mục 9.4"]]:
        r = doc.add_row(t, row, like=r, after=r)

    # ---- Phụ lục C
    t = doc.table("AI_USAGE_ENABLED, AI_USAGE_TIMEZONE")
    r = doc.find_row(t, "AI_USAGE_ENABLED, AI_USAGE_TIMEZONE")
    r = doc.add_row(t, ["Phiên bản", "EDITION (enterprise mặc định | edu: Bản Giáo dục, các biến EDU_* xem TL3)"], like=r, after=r)
    doc.add_row(t, ["Bản Web (index.html, không phải .env)", "API_GATEWAY_URL, WS_GATEWAY_URL, WEB_APP_ACCESS (mục 4.3)"],
                like=r, after=r)

    # ---- Phụ lục G (nguồn)
    p = para(doc, "Mã nguồn ai-platform (AI Platform 6.11.18), ai-work")
    doc.replace_in(p, f"ai-work (AI Workspace, ứng dụng {OLD}), nhánh main ngày 06/12/2026",
                   f"ai-work (AI Workspace, ứng dụng {VER}), nhánh main ngày {DATE}")
    doc.replace_in(p, "khung mã nguồn (ai-workspace PR #23)",
                   "khung mã nguồn (ai-workspace PR #23), Bản Giáo dục (iThunder-AI-OS PR #13, ai-workspace PR #27, #30, #31), "
                   "đóng bản Web (ai-workspace PR #32), tự nhập địa chỉ AI Gateway và AI Workspace 6.12.9 (ai-workspace PR #33, "
                   "#34), cấu hình triển khai 6.12.9 (iThunder-AI-OS PR #15, ai-workspace PR #35)")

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
