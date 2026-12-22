# -*- coding: utf-8 -*-
"""TL1 0.45, TL2 0.38, TL3 0.20 (22/12/2026): cả 9 Tổ chức đã cập nhật ngày 22/12/2026. Bản Giáo dục 94b8b69: VLU-CNTT, VLSC; Bản
Doanh nghiệp 7fd05e2: AI-TECH, TMMJSC, IS-TECH, TOBOIT, AT-GROUP, SATRA, ZODIAC; bản Web 6.12.21; OCR bằng Tesseract (một hệ thống của
IS-TECH chưa cài). Các mục "Những điểm mới" của bản trước giữ nguyên vì là lịch sử.
Đầu vào: thư mục chứa ba tệp .docx bản trước (ĐÃ điền mục lục). Đầu ra: <thư mục ra>/<tên>.src.docx, sau đó chạy build_toc.py.
    python update_9orgs_20261222.py <thư mục bản trước> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import qn  # noqa: E402
from doc_versioning import blank_para, new_section  # noqa: E402
from update_aitech_20261222 import DATE, T1, T2, T3, fix, start  # noqa: E402

ENT = "AI-TECH, TMMJSC, IS-TECH, TOBOIT, AT-GROUP, SATRA, ZODIAC"
ALL = "cả 9 Tổ chức"


def tl1(src, dst):
    doc = start(src, "0.45", "0.44", f"{ALL} đã cập nhật AI Platform và bản Web 6.12.21")
    fix(doc, "AI Platform nhánh main ngày 09/12/2026, đã triển khai tại AI-TECH Center",
        (f"và AI-TECH Center (từ ngày 16/12/2026), các Tổ chức khác chưa xác nhận;",
         f"và AI-TECH Center (từ ngày 16/12/2026), {ALL} đã có từ ngày {DATE};"),
        ("từ ngày 16/12/2026 (Khoa CNTT) hoặc", "từ ngày 16/12/2026 (Khoa CNTT, VLSC) hoặc"),
        (f"nhánh main ngày {DATE} (AI-TECH Center);", f"nhánh main ngày {DATE} (7 Tổ chức còn lại);"),
        (f"(đã triển khai tại Khoa CNTT và AI-TECH Center ngày {DATE}, các Tổ chức khác dùng bản Web 6.12.16);",
         f"(đã triển khai tại {ALL} ngày {DATE});"),
        ("(đã triển khai tại Khoa CNTT) hoặc", "(đã triển khai tại Khoa CNTT, VLSC) hoặc"),
        ("(đã triển khai tại AI-TECH Center);", "(đã triển khai tại 7 Tổ chức còn lại);"))
    fix(doc, "Từ 6.12.16, khung AI Workspace của Tổ chức có thêm nhãn",
        ("(như Khoa CNTT, AI-TECH Center;", f"({ALL} đã có từ ngày {DATE};"))
    fix(doc, "Từ ứng dụng Android 6.12.15, khi AI Platform của Tổ chức đã cập nhật",
        (f"(Khoa CNTT, AI-TECH Center đã có, kiểm tra ngày {DATE}; Tổ chức khác: hỏi Quản trị viên)",
         f"({ALL} đã cập nhật, kiểm tra ngày {DATE})"))
    fix(doc, "có nhận dạng chữ (OCR; Khoa CNTT, AI-TECH Center có từ",
        ("OCR; Khoa CNTT, AI-TECH Center có từ", f"OCR; {ALL} có từ"))
    fix(doc, "Metadata là phần mô tả một tệp: tiêu đề, tác giả",
        (f"Khoa CNTT, AI-TECH Center đã cập nhật (kiểm tra ngày {DATE}); Tổ chức khác: hỏi Quản trị viên.",
         f"{ALL[0].upper() + ALL[1:]} đã cập nhật (kiểm tra ngày {DATE})."))
    fix(doc, "(mục 5.2): Khoa CNTT, AI-TECH Center đã có",
        ("Khoa CNTT, AI-TECH Center đã có, các Tổ chức khác có khi cập nhật AI Platform", f"{ALL} đã có từ ngày {DATE}"))
    fix(doc, "ở địa chỉ công khai /api/org/info của AI Platform để ẩn, hiện từng mục",
        ("(đã chạy tại Khoa CNTT)", "(đã chạy tại Khoa CNTT, VLSC)"),
        ("(đã chạy tại AI-TECH Center)", "(đã chạy tại 7 Tổ chức còn lại)"))
    fix(doc, "nhận dạng chữ trong ảnh chụp và trang PDF quét để RAG, chạy On-Premise",
        (f"(chạy tại Khoa CNTT từ ngày {DATE}, dùng Tesseract)", f"(chạy tại Khoa CNTT, VLSC từ ngày {DATE}, dùng Tesseract)"),
        (f"(chạy tại AI-TECH Center từ ngày {DATE}, dùng Tesseract)",
         f"(chạy tại 7 Tổ chức còn lại từ ngày {DATE}, dùng Tesseract; một hệ thống của IS-TECH chưa cài)"))
    new_section(doc, "Những điểm mới trong bản 0.44", "Những điểm mới trong bản 0.45",
                f"Ngày {DATE}, {ALL} đã cập nhật AI Platform và bản Web 6.12.21 (Bản Giáo dục: Khoa CNTT, VLSC; Bản Doanh nghiệp: {ENT}). "
                "Thiết bị tin cậy, Metadata và nhận dạng chữ (OCR) dùng được ở mọi Tổ chức (riêng một hệ thống của IS-TECH chưa bật OCR); OCR mới thử với ảnh và PDF mẫu, chưa thử với văn "
                "bản quét thật:",
                "So với bản 0.40, AI Workspace 6.12.21",
                "Tải tài liệu lên Kho trên điện thoại: nút kẹp giấy ở khung AI",
                [(f"Nhận dạng chữ (OCR) tại {ALL}", "5.2, 11, Phụ lục C"),
                 (f"Thiết bị tin cậy, Metadata tại {ALL}", "2.5, 5.8")])
    doc.save(dst)
    return doc


def tl2(src, dst):
    doc = start(src, "0.38", "0.37", f"{ALL} đã triển khai bản ngày {DATE}")
    edu, ent = "Bản Giáo dục tại VLU-CNTT", "Bản Doanh nghiệp tại AI-TECH Center"
    edu2, ent2 = "Bản Giáo dục tại VLU-CNTT, VLSC", "Bản Doanh nghiệp tại 7 Tổ chức còn lại"
    fix(doc, "Nhánh main iThunder-AI-OS 7fd05e2 (thiết bị tin cậy, PR #18",
        (f"đã triển khai tại AI-TECH Center cùng bản Web 6.12.21 ngày {DATE} (mục 9.4; trước đó chạy",
         f"đã triển khai cùng bản Web 6.12.21 ngày {DATE} tại {ENT} (mục 9.4; trước đó chạy"),
        ("Riêng VLU-CNTT chạy Bản Giáo dục", "VLU-CNTT, VLSC chạy Bản Giáo dục"),
        ("; các Tổ chức khác dùng bản Web 6.12.16, phiên bản AI Platform chưa xác nhận", ""))
    fix(doc, "Thiết bị tin cậy (iThunder-AI-OS PR #18;", (f"{edu}, {ent}", f"{edu2}; {ent2}"))
    fix(doc, "47 định dạng mặc định). Chỉ tệp PDF", (f"{edu} và {ent}", f"{edu2} và {ent2}"))
    fix(doc, "AI Platform nhận dạng chữ trong ảnh chụp và trang PDF quét từ văn bản giấy để nạp vào Kho Tri thức",
        ("Bản Giáo dục chạy tại VLU-CNTT, Bản Doanh nghiệp chạy tại AI-TECH Center (mục 9.4).",
         "Bản Giáo dục chạy tại VLU-CNTT, VLSC, Bản Doanh nghiệp chạy tại 7 Tổ chức còn lại (mục 9.4)."))
    fix(doc, "Chất lượng: thử trên máy phát triển với Tesseract 5.5.0",
        ("; tại AI-TECH Center, Tesseract cũng đọc đúng một ảnh mẫu.",
         "; tại AI-TECH Center, Tesseract cũng đọc đúng một ảnh mẫu. Tại TMMJSC, IS-TECH, TOBOIT, AT-GROUP, SATRA, ZODIAC, VLSC, một ảnh mẫu "
         "và một trang PDF quét mẫu đọc đúng trong khoảng 0,2 đến 1,7 giây."))
    fix(doc, "Nâng cấp lên bản ngày 22/12/2026 (OCR, thiết bị tin cậy, Metadata; iThunder-AI-OS 7fd05e2",
        ("đã triển khai tại AI-TECH Center)", "đã triển khai tại 7 Tổ chức Bản Doanh nghiệp)"))
    box = doc.find("Đã triển khai ngày 22/12/2026 tại AI-TECH Center bằng gói Bản Doanh nghiệp", "tbl")
    last = doc.note_after(box, "Lưu ý",
                          f"Kết quả ngày {DATE} tại {ALL}. Bản Doanh nghiệp (iThunder-AI-OS 7fd05e2): {ENT}. Bản Giáo dục "
                          "(iThunder-AI-OS-EDU 94b8b69): VLU-CNTT, VLSC. Tất cả dùng bản Web 6.12.21 (đóng) và Tesseract (vie+eng); một hệ "
                          "thống của IS-TECH chưa cài Tesseract nên OCR còn tắt. SATRA chuyển từ EDITION=edu sang Bản Doanh nghiệp, CSDL "
                          "không có bảng đào tạo. Ở mỗi nơi: gói tự kiểm tra đạt, các API cần đăng nhập trả 401, WebSocket kết nối được, "
                          "nhật ký không có lỗi, có bản sao lưu để quay lui. Chưa thử bằng tài khoản người dùng thật.",
                          blank_template=blank_para(doc))
    doc.note_after(last, "Lưu ý",
                   "Một máy chủ chạy từ hai AI Platform trở lên (mỗi Tổ chức một thư mục, một cổng): idc_aiplatform_start.sh cũ dừng mọi "
                   "tiến trình AI Platform trên máy, nên khởi động Tổ chức này làm Tổ chức kia tắt (AI Gateway trả 502). Bản đã sửa "
                   "(iThunder-AI-OS PR #20, iThunder-AI-OS-EDU PR #8) chỉ dừng tiến trình của chính thư mục mình; phải thay script ở mọi thư "
                   "mục trên máy trước khi khởi động. Khi cập nhật, chạy gói với APP_PORT=<cổng> và RDIR=<thư mục>. AI Platform từ hai PR này "
                   "đọc cổng ở biến AIP_PORT trong .env (mặc định 8088): đặt biến này trước khi nâng cấp Tổ chức dùng cổng khác.",
                   blank_template=blank_para(doc))
    # Đoạn trống dồn lại trước mục 9.5 qua nhiều lần thêm hộp: chỉ giữ một
    h = doc.heading("9.5. Triển khai cho Tổ chức mới")
    while h.getprevious().tag == qn("w:p") and h.getprevious().getprevious().tag == qn("w:p") \
            and not doc.text_of(h.getprevious()) and not doc.text_of(h.getprevious().getprevious()):
        doc.body.remove(h.getprevious().getprevious())
    new_section(doc, "Những điểm mới trong bản 0.37", "Những điểm mới trong bản 0.38",
                f"Ngày {DATE}, {ALL} đã cập nhật: Bản Doanh nghiệp 7fd05e2 tại {ENT}; Bản Giáo dục 94b8b69 tại VLU-CNTT, VLSC; bản Web 6.12.21:",
                "Giao diện AI Workspace 6.12.11 được sắp xếp lại",
                "Metadata từng tệp theo mẫu (Dublin Core, Công văn đến / đi",
                [(f"Kết quả triển khai tại {ALL}", "7.9, 9.4"),
                 ("Một máy chủ chạy nhiều AI Platform: script khởi động, AIP_PORT, APP_PORT", "9.4")])
    doc.save(dst)
    return doc


def tl3(src, dst):
    doc = start(src, "0.20", "0.19", "VLSC chạy Bản Giáo dục 94b8b69")
    fix(doc, "Từ 13/12/2026: AI Platform và AI Workspace Bản Giáo dục, kho mã nguồn riêng",
        ("AI-TECH Center và các Tổ chức khác chạy Bản Doanh nghiệp 6.12.x.",
         f"VLSC cũng chạy AI Platform Bản Giáo dục 94b8b69 từ ngày {DATE}, chưa nhập danh mục đào tạo. Các Tổ chức còn lại chạy Bản Doanh "
         "nghiệp 6.12.x."))
    fix(doc, "Các Tổ chức khác, kể cả AI-TECH Center, chạy Bản Doanh nghiệp.",
        ("Các Tổ chức khác, kể cả AI-TECH Center, chạy Bản Doanh nghiệp.",
         f"VLSC chạy Bản Giáo dục 94b8b69 từ ngày {DATE} nhưng chưa nhập danh mục đào tạo (mục 5.2) nên chưa có Lớp HP. Các Tổ chức còn lại "
         "chạy Bản Doanh nghiệp."))
    fix(doc, "sau một lần quét FaceID thành công, điện thoại được tin cậy 30 ngày, lần sau chỉ cần PassCode (TL1, mục 2.5)",
        ("Khoa CNTT đã có", "Khoa CNTT, VLSC đã có"))
    fix(doc, "Bản Doanh nghiệp nhận thêm thiết bị tin cậy và OCR",
        (f"(đã chạy tại AI-TECH Center ngày {DATE})", f"(đã chạy tại 7 Tổ chức từ ngày {DATE})"))
    p = doc.find("VLU-CNTT được cập nhật bằng hai gói này", "p")
    doc.para_after(p, p, f"[[ĐÃ CÓ]] Ngày {DATE}, VLSC được cập nhật từ 4253051 (kho Bản Doanh nghiệp, EDITION=edu) lên AI Platform Bản Giáo dục "
                   "94b8b69 và bản Web 6.12.21 (đóng). Kết quả: gói tự kiểm tra đạt, /api/org/info trả edition = edu, có OCR bằng Tesseract, "
                   "nhật ký không có lỗi. Trợ lý AI lập trình chưa bật (AGENT_API_ENABLED, mục 6.4); danh mục đào tạo chưa có học kỳ, cần nhập "
                   "theo mục 5.2 trước khi dùng Lớp Học phần. Chưa thử bằng tài khoản người dùng thật.")
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    for f, name in ((tl1, T1), (tl2, T2), (tl3, T3)):
        d = f(os.path.join(src, name), os.path.join(out, name[:-5] + ".src.docx"))
        print(f.__name__, len(d.changes), "thay đổi")
