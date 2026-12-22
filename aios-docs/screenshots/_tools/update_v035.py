# -*- coding: utf-8 -*-
"""TL2 bản 0.35 (22/12/2026): nhận dạng chữ OCR ảnh chụp, PDF quét (iThunder-AI-OS PR #19, main 7fd05e2; Bản Giáo dục
iThunder-AI-OS-EDU PR #6, main 94b8b69) và thiết bị tin cậy cho điện thoại (iThunder-AI-OS PR #18, có trong cùng gói triển
khai). Mã đã hợp nhất, gói triển khai đã chuẩn bị, CHƯA triển khai tại Tổ chức nào.
- Trang bìa; "Những điểm mới trong bản 0.35"; mục mới 7.9; 3.3, 4.1, 5.5, 6.4, 7.5, 7.6, 7.7, 9.4, 11.1, 11.3, 12.1, 12.2;
  Phụ lục A.1, C, E.4, E.5, G.
Đầu vào: TL2 bản 0.34 ĐÃ điền mục lục. Đầu ra: bản 0.35 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chạy
build_toc.py TL2 (đọc _tools/toc_work/<tên>.src.docx).
    python update_v035.py <TL2_v034.docx> <thư mục ra>"""
import copy
import os
import sys

from docx.table import Table

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, clone_heading, new_section, unfill_toc  # noqa: E402
from update_v034 import LBL, T2, cell_replace, para  # noqa: E402

DATE = "22/12/2026"

INTRO = [
    f"{LBL} AI Platform nhận dạng chữ trong ảnh chụp và trang PDF quét từ văn bản giấy để nạp vào Kho Tri thức. Việc nhận dạng "
    "chạy On-Premise trên máy chủ của Tổ chức, không gửi tài liệu ra ngoài. Mã ở knowledge/ocr.py, giống nhau ở Bản Doanh "
    "nghiệp (iThunder-AI-OS PR #19, main 7fd05e2) và Bản Giáo dục (iThunder-AI-OS-EDU main 94b8b69); chưa triển khai tại Tổ chức "
    "nào, gói triển khai đã chuẩn bị (mục 9.4).",
    "Cài trên máy chủ AI Platform (cách khuyến nghị, chạy bằng CPU), rồi khởi động lại AI Platform:",
]
CODE = ["sudo apt install tesseract-ocr tesseract-ocr-vie poppler-utils",
        "tesseract --list-langs                      # phải có vie và eng",
        "scripts/start_aiplatform.sh --stop; scripts/start_aiplatform.sh   # hoặc script khởi động của Tổ chức",
        "curl -s http://127.0.0.1:8088/api/org/info  # features phải có \"ocr\":true"]
BULLETS = [
    "Chọn cách nhận dạng bằng OCR_ENGINE. auto (mặc định): dùng Tesseract nếu máy chủ có đủ ngôn ngữ trong OCR_LANGS (vie+eng); "
    "không có thì dùng mô hình thị giác trên Ollama nếu đã đặt OCR_OLLAMA_MODEL; không có cả hai thì OCR tắt. tesseract, ollama: "
    "chỉ dùng cách đó. off: tắt. AI Platform chọn một lần lúc khởi động, nên cài thêm hoặc đổi .env thì phải khởi động lại.",
    "Mô hình thị giác trên Ollama của Tổ chức (ví dụ qwen2.5vl:7b) cần GPU và chậm hơn Tesseract; OCR_OLLAMA_URL để trống thì "
    "dùng OLLAMA_BASE_URL. Chưa thử với mô hình thật.",
    "Ảnh: khi OCR bật, .png .jpg .jpeg .tif .tiff .bmp .webp được thêm vào DATA_FILE_EXTENSIONS nên nạp được vào Kho Tri thức; "
    "khi OCR tắt, ảnh chỉ được lưu và quản trị Metadata (mục 7.8). Cần thư viện Python Pillow.",
    "PDF: trang đã có lớp chữ giữ nguyên; trang có dưới 25 ký tự được coi là trang quét, dựng thành ảnh bằng pdftoppm "
    "(poppler-utils, OCR_PDF_DPI, mặc định 300) rồi nhận dạng. Máy không có pdftoppm thì chỉ đọc các ảnh nhúng trong trang. Mỗi "
    "tệp nhận dạng tối đa OCR_MAX_PAGES trang (50); các trang quét sau đó bị bỏ qua, nên hãy tách tệp dài.",
    "Thời gian: tối đa OCR_TIMEOUT_SECONDS (180 giây) mỗi trang. Nhận dạng chạy ngay trong yêu cầu tải lên hoặc đồng bộ, tệp "
    "nhiều trang có thể mất vài phút và vượt proxy_read_timeout của AI Gateway (đề xuất 600 giây, mục 4.4). Kết quả của 64 tệp "
    "gần nhất được nhớ trong tiến trình, khởi động lại thì mất.",
    "Kết nối Kho đám mây (mục 7.7): khi OCR bật, đồng bộ cũng kéo về và nạp các tệp ảnh. Thư mục có nhiều ảnh làm lần đồng bộ "
    "đầu lâu và tốn CPU; không muốn thì đặt OCR_ENGINE=off.",
    "Tệp PDF quét đã có trong Kho trước khi bật OCR: đồng bộ lại thư mục để nạp; tệp đã nạp được một phần chữ thì dùng "
    "tùy chọn RAG lại cả tệp đã đồng bộ (force).",
]
AFTER = [
    "AI Workspace 6.12.21 cho chọn ảnh khi tải lên nếu /api/org/info trả features.ocr = true; ứng dụng cũ hơn vẫn dùng được, chỉ "
    "không có phần này. Nhật ký ghi [iAIP OCR] kèm tên tệp, số trang đã nhận dạng và số trang lỗi.",
    "Chất lượng: thử trên máy phát triển với Tesseract 5.5.0, ảnh tiếng Việt tạo sẵn đọc đúng, một PDF quét sai dấu một chữ. "
    "Chưa thử văn bản giấy quét thật (chữ mờ, con dấu, bảng, chữ viết tay): người dùng cần đối chiếu với bản gốc khi dùng số "
    f"liệu, tên riêng. Kiểm thử tests/knowledge/test_ocr.py đạt ngày {DATE} (mục 11.1).",
]


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.35, bản dự thảo ngày {DATE} (cập nhật bản 0.34: nhận dạng chữ OCR, thiết bị tin cậy, gói triển khai 7fd05e2)")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1,
                 "mô tả ở mục 7.8, chưa triển khai; gói triển khai đã chuẩn bị (mục 9.4)",
                 "mô tả ở mục 7.8, chưa triển khai. Nhánh main iThunder-AI-OS 7fd05e2 (thiết bị tin cậy, PR #18; nhận dạng chữ "
                 "OCR, PR #19) mô tả ở mục 6.4, 7.9, chưa triển khai; gói triển khai đã chuẩn bị (mục 9.4)")

    new_section(doc, "Những điểm mới trong bản 0.34", "Những điểm mới trong bản 0.35",
                f"Nhận dạng chữ (OCR) và thiết bị tin cậy {LBL} (iThunder-AI-OS main 7fd05e2). Mã đã hợp nhất, gói triển khai AI "
                "Platform đã chuẩn bị, chưa triển khai tại Tổ chức nào:",
                "Giao diện AI Workspace 6.12.11 được sắp xếp lại",
                "Metadata từng tệp theo mẫu (Dublin Core, Công văn đến / đi",
                [("Nhận dạng chữ (OCR) trong ảnh chụp, PDF quét: cài Tesseract, cấu hình OCR_*, giới hạn, xử lý sự cố",
                  "3.3, 4.1, 7.5, 7.7, 7.9, 11.1, 11.3, C"),
                 ("Gói triển khai AI Platform 7fd05e2 (OCR, thiết bị tin cậy, Metadata), thay gói ac2a7ae", "9.4"),
                 ("Thiết bị tin cậy cho điện thoại: biến TRUSTED_DEVICE_DAYS", "6.4, C"),
                 ("/api/org/info trả edition và features để AI Workspace hiện đúng chức năng", "A.1")])

    # ---- 3.3, 4.1
    t = doc.table("Có thể dùng slapd chung qua tunnel")
    r = doc.find_row(t, "Có thể dùng slapd chung qua tunnel")
    doc.add_row(t, ["Tesseract, poppler-utils (tùy chọn)", "tesseract-ocr, tesseract-ocr-vie, poppler-utils",
                    "Chỉ cần khi dùng nhận dạng chữ OCR (mục 7.9); không có thì OCR tự tắt"], like=r, after=r)
    t = doc.table("# 1. Gói hệ thống")
    lines = [doc.text_of(x) for x in t.cell(0, 0)._tc.findall(qn("w:p"))]
    i = lines.index("sudo apt install postgresql-$PGVER-pgvector")
    lines.insert(i + 1, "sudo apt install tesseract-ocr tesseract-ocr-vie poppler-utils   # tùy chọn: OCR (mục 7.9)")
    doc.set_code(t, lines)

    # ---- 5.5
    t = doc.table("DATA_FILE_EXTENSIONS, DATA_UPLOAD_MAX_MB")
    cell_replace(doc, t, "DATA_FILE_EXTENSIONS, DATA_UPLOAD_MAX_MB", 1, "Định dạng và dung lượng tệp Kho Dữ liệu",
                 "Định dạng và dung lượng tệp Kho Dữ liệu; thêm ảnh khi OCR bật (mục 7.9)")

    # ---- 6.4: thiết bị tin cậy
    last = doc.heading("6.5. Tài khoản bị tạm khóa").getprevious()
    while last.tag != qn("w:p") or not doc.text_of(last).strip():
        last = last.getprevious()
    doc.para_after(last, para(doc, "Chia đoạn (knowledge/chunking.py)"),
                   f"{LBL} Thiết bị tin cậy (iThunder-AI-OS PR #18, chưa triển khai): chỉ ứng dụng trên điện thoại. Sau một lần "
                   "quét FaceID thành công, điện thoại có khóa đã đăng ký được đăng nhập chỉ bằng PassCode trong "
                   "TRUSTED_DEVICE_DAYS ngày (mặc định 30, 0 là tắt). Phiên đăng nhập kiểu này phải nhập lại PassCode trước mọi "
                   "thao tác quan trọng, kể cả khi IDENTITY_STEP_UP_ENABLED=false. Người dùng và Quản trị viên bỏ tin cậy được "
                   "từng thiết bị; nhật ký ghi self.login.trusted_device. Cách dùng: TL1, mục 2.5 và 9.1.")

    # ---- 7.5, 7.6, 7.7, 7.8
    t = doc.table("Tải lên Kho Dữ liệu")
    cell_replace(doc, t, "Tải lên Kho Dữ liệu", 2, "chỉ bốn định dạng trên được RAG",
                 "chỉ bốn định dạng trên được RAG, thêm ảnh khi OCR bật (mục 7.9)")
    cell_replace(doc, t, "Đính kèm trong Chat", 2, "pdf, txt, md, docx", "pdf, txt, md, docx; thêm ảnh khi OCR bật")
    doc.replace_in(para(doc, "Chia đoạn (knowledge/chunking.py)"),
                   "nên PDF scan không có lớp chữ sẽ không nạp được; chưa có OCR.",
                   "nên PDF scan không có lớp chữ chỉ nạp được khi AI Platform có OCR (từ 7fd05e2, mục 7.9).")
    t = doc.table("Quy trình thẩm định")
    r = doc.find_row(t, "OCR, phân tích bố cục, bảng biểu")
    doc.set_cell(t, r, 1, "Có OCR lấy chữ từ ảnh, PDF quét (mục 7.9, chưa triển khai); chưa phân tích bố cục, bảng biểu", code=False)
    doc.set_cell(t, r, 2, LBL)
    doc.replace_in(para(doc, "Một chiều, từ đám mây về Kho."), "Tệp PDF, DOCX, TXT, MD (bỏ tệp ẩn",
                   "Tệp PDF, DOCX, TXT, MD, thêm ảnh khi OCR bật (mục 7.9) (bỏ tệp ẩn")
    doc.replace_in(para(doc, "47 định dạng mặc định). Chỉ tệp PDF"), "(DATA_FILE_EXTENSIONS) được xem",
                   "(DATA_FILE_EXTENSIONS; thêm ảnh khi OCR bật, mục 7.9) được xem")

    # ---- 7.9 (trước tiêu đề 8)
    anchor = doc.heading("8. Các chức năng AI").getprevious()
    last = clone_heading(doc, "7.8. Metadata cho Kho Dữ liệu", anchor, "7.9. Nhận dạng chữ (OCR) ảnh chụp, PDF quét")
    tpl = para(doc, "Chia đoạn (knowledge/chunking.py)")
    bullet = para(doc, "Một chiều, từ đám mây về Kho.")
    for text in INTRO:
        last = doc.para_after(last, tpl, text)
    box = copy.deepcopy(doc.find("# 1. Gói hệ thống", "tbl"))
    last.addnext(box)
    doc.set_code(Table(box, doc.d), CODE)
    last = box
    last = doc.para_after(last, blank_para(doc), "")
    for text in BULLETS:
        last = doc.para_after(last, bullet, text)
    for text in AFTER:
        last = doc.para_after(last, tpl, text)

    # ---- 9.4
    box = doc.find("Nâng cấp lên bản ngày 11/12/2026", "tbl")
    doc.note_after(box, "Lưu ý",
                   f"Nâng cấp lên bản ngày {DATE} (OCR, thiết bị tin cậy, Metadata; iThunder-AI-OS 7fd05e2; chưa triển khai tại Tổ "
                   "chức nào): dùng gói này thay gói ac2a7ae. Gói dùng chung cho mọi Tổ chức Bản Doanh nghiệp, 13 tệp, cùng cách "
                   "dùng như gói ngày 09/12/2026, ORGID bắt buộc; .env ghi EDITION=edu thì gói dừng (Bản Giáo dục có gói riêng). "
                   "check nhận bản đang chạy c6a5060, ac2a7ae hoặc 4253051 theo SHA-256 từng tệp, báo máy có tesseract, gói vie, "
                   "pdftoppm, Pillow hay không; apply sao lưu vào .backup-7fd05e2-<giờ>, khởi động lại, in cách nhận dạng đang "
                   "dùng và các định dạng được RAG, lỗi thì tự quay lui. Gói không sửa .env, không cài Tesseract: cài trước theo "
                   "mục 7.9, hoặc cài sau rồi khởi động lại. Chạy gói AI Platform trước, gói Web sau. Đã thử trên máy chuẩn bị "
                   f"gói ngày {DATE} (CSDL cục bộ) từ cả ba bản: check, apply, chạy lại báo đã mới, rollback, tự quay lui, tệp sửa "
                   "tay thì dừng; chưa thử trên máy chủ Tổ chức.", blank_template=blank_para(doc))

    # ---- 11.1, 11.3
    t = doc.table("$AIP tests/identity/run_all.py")
    lines = [doc.text_of(x) for x in t.cell(0, 0)._tc.findall(qn("w:p"))]
    i = lines.index("$AIP tests/knowledge/test_agent_tools.py")
    lines.insert(i + 1, "$AIP tests/knowledge/test_ocr.py   # OCR ảnh, PDF quét (Tesseract, Ollama giả lập)")
    doc.set_code(t, lines)
    t = doc.table("Kết quả ngày 20/11/2026")
    r = doc.find_row(t, "tests/knowledge/test_agent_tools.py")
    doc.add_row(t, ["tests/knowledge/test_ocr.py", f"Đạt (37 kiểm tra, {DATE})",
                    "Tesseract, Ollama giả lập: ảnh, PDF quét, PDF lẫn trang chữ và trang quét, giới hạn, tắt OCR. Tesseract thật "
                    "thử riêng trên máy phát triển"], like=r, after=r)
    t = doc.table("Tệp chưa RAG, PDF scan, sai kho, Ollama embedding lỗi")
    r = doc.find_row(t, "Tệp chưa RAG, PDF scan, sai kho, Ollama embedding lỗi")
    doc.add_row(t, ["Ảnh, PDF quét không nạp được, hoặc AI Workspace không cho chọn ảnh",
                    "OCR đang tắt: thiếu Tesseract hoặc gói vie, OCR_ENGINE=off, chưa khởi động lại; AI Platform cũ hơn 7fd05e2",
                    "Chạy tesseract --list-langs; xem features.ocr ở /api/org/info; tìm [iAIP OCR] trong nhật ký; khởi động lại "
                    "rồi đồng bộ lại tệp (mục 7.9)"], like=r, after=r)

    # ---- 12.1, 12.2
    t = doc.table("Knowledge Object, thẩm định, hiệu lực, reranking, OCR")
    r = doc.find_row(t, "Knowledge Object, thẩm định, hiệu lực, reranking, OCR")
    doc.replace_in(t.rows[r]._tr, "hiệu lực, reranking, OCR", "hiệu lực, reranking, phân tích bố cục")
    doc.replace_in(t.rows[r]._tr, "sổ đăng ký kho, lưu trữ và khôi phục", "sổ đăng ký kho, lưu trữ và khôi phục, OCR (chưa triển khai)")
    t = doc.table("nhật ký truy vấn AI tập trung; metadata tài liệu đầy đủ; OCR; bộ câu hỏi chuẩn")
    r = doc.find_row(t, "metadata tài liệu đầy đủ; OCR; bộ câu hỏi chuẩn")
    doc.replace_in(t.rows[r]._tr, "đoạn kèm tên tài liệu và mục. Còn lại:", "đoạn kèm tên tài liệu và mục; OCR (chưa triển khai). Còn lại:")
    doc.replace_in(t.rows[r]._tr, "metadata tài liệu đầy đủ; OCR; bộ câu hỏi chuẩn", "metadata tài liệu đầy đủ; bộ câu hỏi chuẩn")

    # ---- Phụ lục A.1, C
    t = doc.table("GET /api/org/info")
    cell_replace(doc, t, "GET /api/org/info", 1, "danh mục Tổ chức",
                 "danh mục Tổ chức; từ 7fd05e2 thêm edition và features (edu, comm, mcp_server, ocr)")
    t = doc.table("MODEL_ROUTER_ENABLED, MODEL_ROUTER_DEFAULT_AUTO")
    r = doc.find_row(t, "DATA_META_ENABLED")
    doc.add_row(t, ["Nhận dạng chữ (OCR)", "OCR_ENGINE, OCR_LANGS, OCR_OLLAMA_MODEL, OCR_OLLAMA_URL, OCR_MAX_PAGES, OCR_PDF_DPI, "
                    "OCR_TIMEOUT_SECONDS (mục 7.9)"], like=r, after=r)
    doc.add_row(t, ["Thiết bị tin cậy", "TRUSTED_DEVICE_DAYS (mục 6.4)"], like=r, after=r + 1)
    t = doc.table("Phiên JWT")
    cell_replace(doc, t, "Tệp Kho Dữ liệu", 1, "chỉ bốn định dạng trên được RAG)", "chỉ bốn định dạng trên được RAG, thêm ảnh khi OCR bật)")
    r = doc.find_row(t, "40 trường mỗi mẫu")
    doc.add_row(t, ["Nhận dạng chữ (OCR)", "50 trang quét mỗi tệp; 300 DPI; 180 giây mỗi trang; ảnh thu nhỏ còn tối đa 3.000 điểm "
                    "ảnh mỗi chiều; nhớ kết quả 64 tệp"], like=r, after=r)

    # ---- Phụ lục E.4, E.5, G
    t = doc.table("Xuất tệp PDF, DOCX, TXT, MD có chữ")
    r = doc.find_row(t, "Xuất tệp PDF, DOCX, TXT, MD có chữ")
    doc.replace_in(t.rows[r]._tr, "Xuất tệp PDF, DOCX, TXT, MD có chữ;", "Xuất tệp PDF, DOCX, TXT, MD có chữ (nên dùng, không phụ thuộc OCR);")
    doc.replace_in(para(doc, "Định dạng: PDF có lớp chữ, DOCX, TXT, MD."), "Chưa có OCR.",
                   "Ảnh chụp, PDF quét chỉ nạp được khi AI Platform bật OCR (mục 7.9); nên ưu tiên tệp có chữ vì chính xác hơn.")
    t = doc.table("Căn cứ chính của nội dung hiện trạng")
    cell_replace(doc, t, "Mã nguồn ai-platform", 0, "Metadata cho Kho Dữ liệu (iThunder-AI-OS PR #16, ai-workspace PR #38)",
                 "Metadata cho Kho Dữ liệu (iThunder-AI-OS PR #16, ai-workspace PR #38), thiết bị tin cậy và nhận dạng chữ OCR "
                 "(iThunder-AI-OS PR #18, PR #19, ai-workspace PR #49)")

    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = tl2(src, os.path.join(out, T2[:-5] + ".src.docx"))
    print("tl2", len(d.changes), "thay đổi")
