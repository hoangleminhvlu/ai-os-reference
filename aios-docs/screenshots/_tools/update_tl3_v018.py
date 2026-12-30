# -*- coding: utf-8 -*-
"""TL3 bản 0.18 (22/12/2026): VLU-CNTT chạy AI Platform Bản Giáo dục 94b8b69 và bản Web 6.12.21 từ ngày 22/12/2026; Trợ lý AI lập
trình đã bật và có lượt gọi thật; đăng ký học phần Học kỳ 252 đã kết thúc, bản Web đóng.
- Trang bìa; hộp "Ý nghĩa nhãn"; hộp 1.1; 1.4 (đăng nhập, đoạn mới OCR); 5.1; 5.8; 6.1; 6.4. Không thêm ảnh màn hình.
Đầu vào: TL3 bản 0.17 ĐÃ điền mục lục. Đầu ra: <thư mục ra>/<tên>.src.docx, sau đó chạy build_toc.py TL3.
    python update_tl3_v018.py <TL3_v017.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import flip_label, unfill_toc  # noqa: E402
from update_tl3_v017 import OK, RELEASES, T3, para_with  # noqa: E402

DATE = "22/12/2026"


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.18, bản dự thảo ngày {DATE} (cập nhật bản 0.17: Khoa CNTT chạy AI Platform Bản Giáo dục mới và bản Web 6.12.21, "
                 "có OCR, thiết bị tin cậy, Trợ lý AI lập trình)")
    row = t.rows[doc.find_row(t, "Phiên bản phần mềm đối chiếu")]._tr
    for old, new in [
            ("bản Web cập nhật ngày 09/12/2026; gói triển khai Bản Giáo dục ngày 13/12/2026 chưa chạy.",
             f"bản Web cập nhật ngày 09/12/2026; hiện chạy AI Platform Bản Giáo dục 94b8b69 và bản Web 6.12.21 (triển khai ngày {DATE})."),
            ("phát hành ngày 14/12/2026, bản Web 6.12.14 chưa triển khai;", "phát hành ngày 14/12/2026;"),
            ("cần AI Platform Bản Giáo dục 4632629 (gói triển khai chưa chạy);",
             "cần AI Platform Bản Giáo dục từ 4632629 (Khoa CNTT đã có);"),
            ("d85f7b9 trả bản, chức năng cho AI Workspace (chưa triển khai);",
             "từ d85f7b9 trả bản, chức năng cho AI Workspace, từ 94b8b69 có nhận dạng chữ OCR (Khoa CNTT đã có cả hai); ứng dụng "
             "6.12.21 phát hành ngày 21/12/2026;")]:
        doc.replace_in(row, old, new)

    # ---- hộp "Ý nghĩa nhãn"
    box = doc.find("Lưu ý. Từ ngày 07/12/2026, Bản Giáo dục chạy dùng thử", "tbl")
    doc.replace_in(box, "DevOps Lab (mục 2.7, 3.7, 5.3), chuyển đổi tệp, lịch sử từ AI-LMS (mục 5.4 đến 5.7) và Trợ lý AI lập trình "
                        "(chương 6) mang nhãn",
                   f"Ngày {DATE}, Khoa CNTT cập nhật AI Platform Bản Giáo dục và bản Web 6.12.21; Trợ lý AI lập trình (chương 6) đã bật "
                   "và có lượt gọi thật nên mang nhãn ĐÃ CÓ. DevOps Lab (mục 2.7, 3.7, 5.3) và chuyển đổi tệp, lịch sử từ AI-LMS (mục "
                   "5.4 đến 5.7) mang nhãn")

    # ---- hộp 1.1
    box = doc.find("Lưu ý. Bản Giáo dục đã triển khai dùng thử tại AI Gateway", "tbl")
    doc.set_note(box,
                 "Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, "
                 "https://ai-tech.vlu.edu.vn) ngày 07/12/2026, có dữ liệu đào tạo thật: danh mục từ AI-LMS và Lớp HP, người học của "
                 "Học kỳ 252 (mục 5.2). Đăng ký học phần Học kỳ 252 (mục 2.2) đã kết thúc lúc 23:59 ngày 20/12/2026; cần đổi lớp, rút "
                 "môn sau hạn thì liên hệ người giám sát môn hoặc Khoa. Các Tổ chức khác, kể cả AI-TECH Center, chạy Bản Doanh nghiệp. "
                 f"**Bản Web của Khoa CNTT đã đóng**: dùng ứng dụng Windows, Android, Linux mới nhất (6.12.21, trang phát hành {RELEASES}), "
                 "lần đầu mở nhập địa chỉ AI Gateway của Khoa (https://ai-tech.vlu.edu.vn) rồi đăng nhập; mục Lớp Học phần có ngay "
                 "trong ứng dụng. Từ 6.12.16 (ngày 16/12/2026), **một ứng dụng cho mọi AI Platform** có cả Trợ lý AI lập trình (chương "
                 "6), thay cho ứng dụng riêng **iThunder AI Workspace EDU** (6.12.13 đến 6.12.15, dừng phát triển): người đang dùng bản "
                 "EDU hãy cài ứng dụng mới rồi gỡ bản EDU (mục 1.4). Ứng dụng cho iPhone, iPad, máy Mac chưa phát hành công khai: đăng "
                 "ký cài đặt bằng thẻ iPhone, iPad, máy Mac trên trang web của Khoa (TL1, mục 2.4); trong lúc chờ, dùng máy Windows, "
                 "máy Linux (ứng dụng Linux bản thử nghiệm, TL1, mục 2.8) hoặc điện thoại Android (ví dụ máy của phòng thực hành), hoặc "
                 "liên hệ Khoa.",
                 note="Hộp Lưu ý 1.1: đăng ký HK252 đã kết thúc, bản Web đóng, ứng dụng 6.12.21")

    # ---- 1.4
    doc.replace_in(para_with(doc, "Mục Lớp Học phần có trên ứng dụng Windows, Android từ bản 6.12.8"),
                   "(bản hiện hành 6.12.16)", "(bản hiện hành 6.12.21)")
    p = para_with(doc, "Từ ứng dụng Android 6.12.15 (cả iThunder AI Workspace EDU)")
    doc.replace_in(p, "Chưa Tổ chức nào cập nhật, kể cả Khoa CNTT.", f"Khoa CNTT đã có (kiểm tra ngày {DATE}).")
    flip_label(doc, "Từ ứng dụng Android 6.12.15 (cả iThunder AI Workspace EDU)")
    last = para_with(doc, "xem lớp, thời khóa biểu, điểm không phải nhập lại PassCode")   # hết phần đăng nhập
    doc.para_after(last, p, f"**Tài liệu scan, ảnh chụp** {OK}. Tại Khoa CNTT, từ ngày {DATE}, giáo trình, đề cương scan (PDF quét) và ảnh "
                         "chụp tải lên Kho được nhận dạng chữ (OCR, tiếng Việt và tiếng Anh) ngay trên máy chủ của Khoa để AI trả lời "
                         "được; chọn ảnh khi tải lên cần ứng dụng 6.12.21 (TL1, mục 5.2). Chữ mờ, chữ viết tay, công thức, bảng biểu "
                         "có thể đọc sai: đối chiếu với bản gốc. Mới thử trên máy chủ với một ảnh mẫu, chưa thử với giáo trình quét thật.")

    # ---- 5.1
    p = para_with(doc, "Ngày 16/12/2026, chỉ còn một AI Workspace cho mọi AI Platform")
    doc.replace_in(p, "AI Platform Bản Giáo dục trả thông tin này từ d85f7b9 (chưa triển khai);",
                   "AI Platform Bản Giáo dục trả thông tin này từ d85f7b9 (Khoa CNTT đã có);")
    doc.replace_in(p, "Bản Doanh nghiệp 6.12.x chỉ nhận sửa lỗi.",
                   f"Bản Doanh nghiệp nhận thêm thiết bị tin cậy và OCR ở nhánh main ngày {DATE}, chưa triển khai.")
    flip_label(doc, "Ngày 16/12/2026, chỉ còn một AI Workspace cho mọi AI Platform")
    p = para_with(doc, "Gói triển khai Bản Giáo dục (13/12/2026, chưa chạy ở Tổ chức nào)")
    doc.set_para(p, f"{OK} Gói triển khai Bản Giáo dục: gói AI Platform kiểm tra đúng Tổ chức và bản đang chạy, dừng nếu .env không ghi "
                    "EDITION=edu, không sửa .env, sao lưu, khởi động lại, tự kiểm tra và tự quay lui khi có lỗi; gói Web giữ "
                    "API_GATEWAY_URL của Tổ chức và đóng bản Web mặc định, trang giới thiệu dẫn tới ứng dụng chung. Chạy gói AI "
                    "Platform trước, gói Web sau.", note="5.1: gói triển khai Bản Giáo dục đã chạy")
    doc.para_after(p, p, f"{OK} Ngày {DATE}, VLU-CNTT được cập nhật bằng hai gói này: AI Platform Bản Giáo dục từ d85f7b9 lên 94b8b69, bản "
                         "Web từ 6.12.16 lên 6.12.21 (đóng). Kết quả: gói tự kiểm tra đạt, /api/org/info trả edition = edu và đủ "
                         "chức năng (Giáo dục, Trợ lý AI lập trình, Trao đổi trực tuyến, MCP Server, OCR), nhật ký không có lỗi. "
                         "OCR dùng Tesseract (vie+eng) cài trên máy chủ, OCR_ENGINE để mặc định auto (TL2, mục 7.9). Chưa thử bằng "
                         "tài khoản người dùng thật: đăng nhập, FaceID, hỏi AI từ tài liệu quét thật.")

    # ---- 5.8, 6.1, 6.4
    flip_label(doc, "biến TRUSTED_DEVICE_DAYS của AI Platform (mặc định 30 ngày, 0 là tắt)")
    flip_label(doc, "Trợ lý AI lập trình là phần mềm chạy trên máy tính của bạn, đọc mã nguồn")
    doc.replace_in(para_with(doc, "Sinh viên chưa được dùng theo mặc định"), "(mục 6.4).",
                   f"(mục 6.4). Tại Khoa CNTT (kiểm tra ngày {DATE}), giảng viên, giảng viên thỉnh giảng, đối tác và sinh viên được tạo khóa.")
    doc.replace_in(para_with(doc, "Khi nào thấy: Tổ chức đã cập nhật AI Platform Bản Giáo dục"),
                   "(chưa Tổ chức nào bật). Trên bản Web", f"(Khoa CNTT đã bật, kiểm tra ngày {DATE}). Trên bản Web")
    flip_label(doc, "Dành cho kỹ sư vận hành. Sau khi cập nhật AI Platform Bản Giáo dục (mục 5.1), chức năng vẫn tắt")
    doc.replace_in(para_with(doc, "Đã thử ngày 13/12/2026 trên máy phát triển: bộ kiểm thử tests/agent_gateway"),
                   "Chưa thử: máy chủ của Tổ chức, nginx thật, phần mềm Claude Code, OpenCode thật qua AI Gateway thật, cả lớp dùng "
                   "cùng lúc.",
                   "Từ ngày 21/12/2026, AI Gateway của Khoa CNTT đã nhận lượt gọi thật bằng khóa Trợ lý AI, On-Clouds để tắt. Chưa xác "
                   "nhận: phần mềm Claude Code, OpenCode thật qua AI Gateway của Khoa, cả lớp dùng cùng lúc.")
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = tl3(src, os.path.join(out, T3[:-5] + ".src.docx"))
    print("tl3", len(d.changes), "thay đổi")
