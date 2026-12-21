# -*- coding: utf-8 -*-
"""TL1 bản 0.41 (21/12/2026): AI Workspace 6.12.21 (ai-workspace PR #48, #49, #50, main 80cc58a, Release v6.12.21) và
AI Platform Bản Giáo dục nhận dạng chữ OCR (iThunder-AI-OS-EDU PR #6, main 94b8b69, chưa triển khai).
- Đăng ký cài đặt trên iPhone, iPad, máy Mac từ trang Web (thẻ + hộp đăng ký soạn sẵn email): 2.4 (đoạn mới + ảnh màn
  hình mới), 2.8 (bảng), 3.4, 11, 12.1; ảnh trang Web đã đóng chụp lại.
- Tải tài liệu lên Kho trên điện thoại (giao diện gọn): 3.3, 3.4 (ảnh giao diện gọn chụp lại), 12.1.
- OCR ảnh chụp, PDF quét khi AI Platform có: 3.2, 5.2, 5.3 (cảnh báo), 11 (Định hướng), 12.x, 13, Phụ lục C.
- Tên tệp tải về 6.12.16 -> 6.12.21.
Không ghi địa chỉ email của bộ phận hỗ trợ kỹ thuật (đối tác) trong tài liệu công khai: ảnh hộp đăng ký thay bằng chỗ giữ chỗ.
Đầu vào: TL1 bản 0.40 ĐÃ điền mục lục. Đầu ra: bản 0.41 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chạy
build_toc.py TL1 (đọc _tools/toc_work/<tên>.src.docx).
    python update_tl1_v041.py <TL1_v040.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, insert_picture, new_section, renumber_shots, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE = "21/12/2026"
DEV = "[[ĐANG PHÁT TRIỂN]]"
SHOT = lambda n: os.path.join(HERE, "..", n)  # noqa: E731
CAP = "Ảnh màn hình 9. "     # chú thích mẫu (ảnh Trang Kho Dữ liệu), như bản 0.37, 0.39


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


def replace_picture_fit(doc, caption_needle, path):
    """Thay ảnh ngay trước chú thích, giữ chiều rộng, tính lại chiều cao theo tỉ lệ ảnh mới."""
    from PIL import Image
    cap = doc.find(caption_needle, "p")
    pic = cap.getprevious()
    blip = pic.find(".//" + qn("a:blip"))
    part = doc.d.part.related_parts[blip.get(qn("r:embed"))]
    with open(path, "rb") as f:
        part._blob = f.read()
    w, h = Image.open(path).size
    for tag in ("wp:extent", "a:ext"):
        for e in pic.iter(qn(tag)):
            e.set("cy", str(int(int(e.get("cx")) * h / w)))
    doc.changes.append(f"Thay ảnh: {caption_needle[:60]}")
    return cap


def set_caption_text(doc, cap, title):
    runs = cap.findall(qn("w:r"))
    runs[1].find(qn("w:t")).text = title
    for r in runs[2:]:
        cap.remove(r)


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.41, bản dự thảo ngày {DATE} (cập nhật bản 0.40: ứng dụng 6.12.21, đăng ký cài đặt trên thiết bị Apple, "
                 "tải lên trên điện thoại, nhận dạng chữ OCR)")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1, "AI Workspace nhánh main ngày 16/12/2026;",
                 f"AI Workspace nhánh main ngày {DATE};")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1, "nhánh main ngày 16/12/2026 (chưa triển khai);",
                 f"nhánh main ngày 16/12/2026 (chưa triển khai); ứng dụng Windows, Linux, Android 6.12.21 (tải lên trên "
                 f"điện thoại) phát hành ngày {DATE}; đăng ký cài đặt trên thiết bị Apple ở bản Web nhánh main ngày {DATE} "
                 f"(chưa triển khai); nhận dạng chữ OCR cần AI Platform Bản Giáo dục nhánh main ngày {DATE} (chưa triển "
                 "khai);")

    new_section(doc, "Những điểm mới trong bản 0.40", "Những điểm mới trong bản 0.41",
                f"So với bản 0.40, AI Workspace 6.12.21 (phát hành ngày {DATE}) và AI Platform Bản Giáo dục có thêm các chức "
                f"năng sau {DEV}:",
                "So với bản 0.39, AI Workspace có một ứng dụng cho mọi AI Platform",
                "Một ứng dụng cho mọi AI Platform; ứng dụng iThunder AI Workspace EDU dừng phát triển",
                [("Đăng ký cài đặt AI Workspace trên iPhone, iPad, máy Mac từ trang Web của Tổ chức", "2.4, 2.8, 12.1"),
                 ("Tải tài liệu lên Kho trên điện thoại: nút kẹp giấy ở khung AI và nút Tải lên ở trang Kho Dữ liệu",
                  "3.2, 3.3, 3.4, 12.1"),
                 ("AI đọc được ảnh chụp và PDF quét từ giấy nhờ nhận dạng chữ (OCR) khi AI Platform của Tổ chức có",
                  "5.2, 5.3, 11, 12, 13, Phụ lục C"),
                 ("Tên tệp tải về theo bản 6.12.21", "2.8")])

    # ---- 2.4: trang Web đã đóng (thẻ iPhone, iPad, máy Mac) + đoạn mới Đăng ký cài đặt trên thiết bị Apple + ảnh
    p = para_with(doc, "Bản Web đã đóng ")
    doc.replace_in(p, "iPhone, iPad, máy Mac chưa có ứng dụng cài được (đang build thử, mục 2.8).",
                   "iPhone, iPad, máy Mac chưa có ứng dụng tải về được; từ bản Web 6.12.21, trang có thẻ iPhone, iPad, "
                   "máy Mac để đăng ký cài đặt (xem dưới đây).")
    cap = replace_picture_fit(doc, "Ảnh màn hình 2. Bản Web đã đóng", SHOT("tl1_30_web_portal.png"))
    set_caption_text(doc, cap, "Bản Web đã đóng: trang giới thiệu iThunder AI OS, tải ứng dụng (cả thẻ iPhone, iPad, máy "
                               "Mac), địa chỉ AI Gateway (dữ liệu mẫu)")
    x = doc.para_after(cap, p,
                       f"**Đăng ký cài đặt trên iPhone, iPad, máy Mac** {DEV}. Ứng dụng AI Workspace cho thiết bị Apple "
                       "đang trong giai đoạn phát triển, hoàn thiện nên chưa có trên App Store. Nếu bạn đã có tài khoản "
                       "iThunder AI OS (đã nhận email kích hoạt hoặc được cấp PassCode), bạn đăng ký để được cài đặt ngay từ "
                       "trang Web của Tổ chức (bản Web 6.12.21 trở lên, cả khi bản Web đã đóng hoặc ở thông báo Nên dùng "
                       "ứng dụng AI Workspace). Mở trang bằng iPhone, iPad hoặc máy Mac thì thẻ này được làm nổi bật và đứng "
                       "đầu danh sách:")
    steps = ["Bấm thẻ **iPhone, iPad, máy Mac**. Hộp **Đăng ký cài đặt trên thiết bị Apple** hiện ra.",
             "Nhập **Email tài khoản iThunder AI OS** (email đã đăng ký) và **Họ và tên**; chọn thiết bị cần cài "
             "(**iPhone**, **iPad**, **Máy Mac (macOS)**, chọn được nhiều thiết bị); nhập **Apple ID** nếu khác email "
             "tài khoản (không bắt buộc).",
             "Đánh dấu ô xác nhận đã đăng ký tài khoản thành công, rồi bấm **Soạn email đăng ký**: ứng dụng thư của "
             "bạn mở sẵn thư gửi bộ phận hỗ trợ kỹ thuật, kèm tên Tổ chức và địa chỉ AI Gateway. Kiểm tra rồi gửi thư "
             "từ chính hộp thư của email tài khoản. Máy không có ứng dụng thư: bấm **Sao chép nội dung** rồi dán vào "
             "trang email bạn đang dùng.",
             "Bộ phận hỗ trợ kỹ thuật kích hoạt phần mềm cho thiết bị Apple của bạn và gửi hướng dẫn cài đặt qua Email "
             "tài khoản."]
    step_tpl = para_with(doc, "Bấm Tiếp tục bằng Web App để vào trang Đăng nhập như bình thường.")
    for s in steps:
        x = doc.para_after(x, step_tpl, s)
    w = doc.note_after(x, "Lưu ý", "Không ghi PassCode hay mật khẩu vào thư. Chưa có tài khoản thì liên hệ Quản trị viên "
                       "của Tổ chức để đăng ký trước. Trong lúc chờ hướng dẫn, hãy dùng máy Windows 11, máy Linux hoặc điện "
                       "thoại Android.", blank_template=blank_para(doc))
    insert_picture(doc, w, SHOT("tl1_25_apple_request.png"),
                   "Đăng ký cài đặt trên iPhone: thẻ iPhone, iPad, máy Mac được làm nổi bật (trái) và hộp Đăng ký cài đặt "
                   "trên thiết bị Apple (phải; địa chỉ email hỗ trợ kỹ thuật được che, dữ liệu mẫu)",
                   shot_width(doc, CAP) * 0.6, CAP)

    p = para_with(doc, "Bấm Windows Desktop hoặc Android Mobile để mở trang phát hành")
    doc.replace_in(p, "iPhone, iPad, máy Mac chưa có ứng dụng cài được; bản cho các thiết bị này đang build thử (mục 2.8).",
                   "iPhone, iPad, máy Mac chưa có ứng dụng tải về được: dùng thẻ iPhone, iPad, máy Mac để đăng ký cài đặt "
                   "(xem trên).")

    # ---- 2.8: bản mới nhất, bảng thiết bị Apple, tên tệp
    p = para_with(doc, "Ngoài trình duyệt web, bạn có thể dùng AI Workspace như một ứng dụng")
    doc.replace_in(p, "Bản mới nhất 6.12.16 cho Windows, Linux và Android",
                   "Bản mới nhất 6.12.21 cho Windows, Linux và Android")
    n = 0
    for el in doc.body.iter(qn("w:t")):
        if el.text and "iThunder-AI-Workspace-6.12.16-" in el.text:
            el.text = el.text.replace("iThunder-AI-Workspace-6.12.16-", "iThunder-AI-Workspace-6.12.21-")
            n += 1
    assert n >= 6, n
    doc.changes.append(f"2.8: tên tệp 6.12.16 -> 6.12.21 ({n} chỗ)")
    t = doc.table("iPhone, iPad (iOS, iPadOS)")
    r = doc.find_row(t, "iPhone, iPad (iOS, iPadOS)")
    old = doc.text_of(t.cell(r, 2)._tc)
    assert "Đang build thử, chưa phát hành" in old, old
    doc.replace_in(t.cell(r, 2)._tc, "Đang build thử, chưa phát hành",
                   "Chưa có trên App Store; đăng ký cài đặt ở trang Web của Tổ chức (mục 2.4)")
    r = doc.find_row(t, "Máy Mac (macOS 11 trở lên")
    txt = doc.text_of(t.cell(r, 2)._tc)
    if "Đang build thử" in txt:
        doc.replace_in(t.cell(r, 2)._tc, "Đang build thử, chưa phát hành",
                       "Chưa có trên App Store; đăng ký cài đặt ở trang Web của Tổ chức (mục 2.4)")
    else:
        doc.changes.append(f"2.8: hàng Máy Mac giữ nguyên ({txt[:60]})")

    # ---- 3.2: nút kẹp giấy, 3.3: Kho Dữ liệu
    p = para_with(doc, "Dưới cùng: ô nhập câu hỏi, nút kẹp giấy để đính kèm tài liệu")
    doc.replace_in(p, "(PDF, Word, văn bản, Markdown)",
                   "(PDF, Word, văn bản, Markdown; thêm ảnh chụp khi AI Platform có nhận dạng chữ OCR, mục 5.2)")
    p = para_with(doc, "Từ 6.12.14, trên điện thoại trang này chỉ để tra cứu")
    doc.replace_in(p, "Từ 6.12.14, trên điện thoại trang này chỉ để tra cứu: không có Tải lên, Đồng bộ Kho Tri thức, RAG, "
                      "xóa, Cài đặt Kho (mục 3.4).",
                   "Trên điện thoại (giao diện gọn), trang này để tra cứu và tải lên: từ 6.12.21 có nút Tải lên khi bạn có "
                   "quyền Quản trị Kho; không có Đồng bộ Kho Tri thức, RAG, xóa, Cài đặt Kho (mục 3.4).")

    # ---- 3.4: giao diện gọn
    p = para_with(doc, "Trên điện thoại, dùng ứng dụng AI Workspace cho Android (mục 2.8)")
    doc.replace_in(p, "Ứng dụng cho iPhone, iPad là ", "Ứng dụng cho iPhone, iPad đang phát triển (đăng ký cài đặt, mục 2.4), ")
    doc.replace_in(p, "ĐỊNH HƯỚNG", "ĐANG PHÁT TRIỂN")
    p = para_with(doc, "Ô nhập không có nút đính kèm tệp; lệnh nhanh chỉ còn")
    doc.replace_in(p, "Ô nhập không có nút đính kèm tệp;",
                   "Từ 6.12.21, ô nhập có nút kẹp giấy để tải tài liệu lên Kho Dữ liệu – Tri thức đang chọn (khi bạn có "
                   "quyền tải lên);")
    p = para_with(doc, "Kho Dữ liệu chỉ đọc: chọn Kho, xem thư mục, tệp")
    doc.replace_in(p, "Kho Dữ liệu chỉ đọc", "Kho Dữ liệu xem và tải lên")
    doc.replace_in(p, "tìm theo metadata; tải lên, xóa tệp, RAG,",
                   "tìm theo metadata; từ 6.12.21 bấm Tải lên để tải tệp vào thư mục đang xem (tệp văn bản tự RAG; ảnh, "
                   "PDF quét khi AI Platform có OCR). Xóa tệp, RAG thủ công, sửa metadata,")
    p = para_with(doc, "iPhone, iPad (khi có ứng dụng): tiêu đề trang nằm dưới thanh trạng thái")
    doc.replace_in(p, "(khi có ứng dụng)", "(khi được cài đặt, mục 2.4)")
    cap = replace_picture_fit(doc, "Giao diện gọn trên điện thoại: khung AI, Tra cứu - Kho Dữ liệu", SHOT("tl1_23_compact_ui.png"))
    set_caption_text(doc, cap, "Giao diện gọn trên điện thoại 6.12.21: khung AI (nút kẹp giấy), Tra cứu - Kho Dữ liệu (nút "
                               "Tải lên) và tab Tôi (dữ liệu mẫu)")

    # ---- 5.2, 5.3: định dạng, cảnh báo PDF quét
    x = doc.para_after(para_with(doc, "Bước 4Chờ tệp xuất hiện với trạng thái Đã RAG."),
                       para_with(doc, "Thông báo trên bản Web chưa đóng."),
                       f"Trên điện thoại (giao diện gọn, từ 6.12.21) {DEV}: chạm tab **Tra cứu**, chọn **Kho Dữ liệu**, "
                       "bấm **Tải lên**; hoặc chạm nút kẹp giấy ở khung AI. Tệp văn bản tự RAG; các thao tác khác làm trên "
                       "máy tính.")
    doc.changes.append("5.2: tải lên trên điện thoại")
    t = doc.table("Tối đa 50 MB mỗi tệp")
    r = doc.find_row(t, "Định dạng")
    doc.replace_in(t.rows[r]._tr, "nhưng chỉ bốn định dạng trên được RAG (mục 5.8)",
                   "nhưng chỉ bốn định dạng trên được RAG (mục 5.8). Khi AI Platform của Tổ chức có nhận dạng chữ (OCR, "
                   "đang phát triển, mục 5.3): RAG được cả ảnh chụp (PNG, JPG, TIFF, BMP, WEBP) và PDF quét từ giấy")
    r = doc.find_row(t, "Đính kèm bằng nút kẹp giấy")
    doc.replace_in(t.rows[r]._tr, "PDF, Word, văn bản, Markdown;", "PDF, Word, văn bản, Markdown (thêm ảnh khi có OCR);")
    p = para_with(doc, "PDF được quét từ giấy có thể không đọc được.")
    doc.replace_in(p, "Hệ thống hiện đọc phần chữ có sẵn trong tệp, chưa có chức năng nhận dạng chữ từ ảnh (OCR).",
                   "AI Platform 6.12.x chỉ đọc phần chữ có sẵn trong tệp. AI Platform Bản Giáo dục từ nhánh main ngày "
                   f"{DATE} (khi Tổ chức đã cập nhật và cài chương trình nhận dạng chữ) tự nhận dạng chữ (OCR) trang quét và "
                   "ảnh chụp ngay trên máy chủ của Tổ chức, không gửi ra ngoài; tệp nhiều trang quét có thể mất vài phút, "
                   "bản chụp mờ, nghiêng có thể đọc sai.")
    doc.replace_in(p, "hãy dùng bản PDF có thể bôi đen chữ, hoặc tệp Word.",
                   "hãy dùng bản PDF có thể bôi đen chữ, tệp Word, hoặc chụp lại rõ, thẳng hơn.")

    # ---- 11: Định hướng
    t = doc.table("Nhận dạng chữ (OCR)")
    r = doc.find_row(t, "Nhận dạng chữ (OCR)")
    doc.replace_in(t.rows[r]._tr, "AI đọc được tài liệu quét từ giấy",
                   "AI đọc được tài liệu quét từ giấy (đang phát triển: AI Platform Bản Giáo dục, mục 5.3)")
    r = doc.find_row(t, "ứng dụng cho iPhone, iPad, máy Mac (đang build thử")
    doc.replace_in(t.rows[r]._tr, "(đang build thử, phát hành qua TestFlight)",
                   "(đang phát triển; nay đăng ký cài đặt ở trang Web, mục 2.4; sau phát hành qua App Store)")

    # ---- 12.1
    t = doc.table("Tôi không nhận được PassCode?")
    r = doc.find_row(t, "Tổ chức của bạn đã đóng bản Web.")
    doc.replace_in(t.rows[r]._tr, "Ứng dụng cho iPhone, iPad, máy Mac chưa phát hành (đang build thử): dùng máy Windows 11, "
                                  "máy Linux hoặc điện thoại Android, hoặc liên hệ Quản trị viên.",
                   "Dùng iPhone, iPad, máy Mac: bấm thẻ iPhone, iPad, máy Mac trên trang đó để đăng ký cài đặt (mục 2.4); "
                   "trong lúc chờ, dùng máy Windows 11, máy Linux hoặc điện thoại Android.")
    r = doc.find_row(t, "Trên điện thoại không thấy Quản trị Định danh, Kho Tri thức, nút Tải lên?")
    doc.set_cell(t, r, 0, "Trên điện thoại không thấy Quản trị Định danh, Kho Tri thức, nút xóa, RAG?", code=False)
    doc.set_cell(t, r, 1, "Từ 6.12.14, điện thoại dùng giao diện gọn: các chức năng quản trị và xóa, RAG thủ công làm trên "
                          "máy tính hoặc máy tính bảng. Từ 6.12.21, tải lên được ngay trên điện thoại (nút Tải lên ở Kho Dữ "
                          "liệu, nút kẹp giấy ở khung AI) khi bạn có quyền; ứng dụng cũ hơn chưa có, hãy cập nhật. Quyền "
                          "của bạn không đổi (mục 3.4).", code=False)
    r = doc.add_row(t, ["Muốn cài AI Workspace trên iPhone, iPad, máy Mac?",
                        "Ứng dụng chưa có trên App Store. Mở trang Web AI Workspace của Tổ chức, bấm thẻ iPhone, iPad, máy "
                        "Mac và gửi email đăng ký từ email tài khoản; bạn nhận hướng dẫn cài đặt qua email (mục 2.4)."],
                    like=r, after=r)

    # ---- 12.x, 13: PDF quét
    p = para_with(doc, "và PDF có phải bản quét không")
    doc.replace_in(p, "và PDF có phải bản quét không.",
                   "và PDF có phải bản quét không (bản quét chỉ đọc được khi AI Platform có OCR, mục 5.3).")
    p = para_with(doc, "AI chỉ đọc được PDF, Word, văn bản, Markdown.")
    doc.replace_in(p, "AI chỉ đọc được PDF, Word, văn bản, Markdown.",
                   "AI đọc được PDF, Word, văn bản, Markdown; ảnh chụp và PDF quét khi AI Platform có OCR (mục 5.3).")
    p = para_with(doc, "Tệp là ảnh quét hoặc không có chữ.")
    doc.replace_in(p, "Tệp là ảnh quét hoặc không có chữ.",
                   "Tệp là ảnh quét hoặc không có chữ, và AI Platform chưa có OCR (hoặc OCR không đọc được).")

    # ---- Phụ lục C
    p = para_with(doc, "Chức năng theo AI Platform ")
    doc.replace_in(p, "MCP Server) ở địa chỉ", "MCP Server; từ ứng dụng 6.12.21 thêm Nhận dạng chữ OCR) ở địa chỉ")
    doc.para_after(p, p, f"**Nhận dạng chữ (OCR)** {DEV}. AI Platform Bản Giáo dục nhánh main ngày {DATE} (chưa triển "
                         "khai) nhận dạng chữ trong ảnh chụp và trang PDF quét để RAG, chạy On-Premise trên máy chủ của Tổ "
                         "chức: chương trình Tesseract (tiếng Việt và tiếng Anh) hoặc mô hình thị giác trên Ollama của Tổ "
                         "chức. Kỹ sư vận hành cài Tesseract kèm gói tiếng Việt và poppler-utils trên máy chủ AI Platform, chọn "
                         "cách nhận dạng bằng biến OCR_ENGINE (mặc định auto). Khi OCR chạy, AI Workspace 6.12.21 cho "
                         "chọn cả ảnh khi tải lên; AI Platform chưa có OCR thì giữ như trước.")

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
