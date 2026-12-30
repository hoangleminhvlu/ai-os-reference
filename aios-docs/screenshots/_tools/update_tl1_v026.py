# -*- coding: utf-8 -*-
"""TL1 bản 0.26 (06/12/2026): chế độ Tự động, AI Gateway tự chọn mô hình theo câu hỏi (iThunder-AI-OS #14 main 4b9af6e,
ai-workspace #28 main 265d81d), nhãn ĐANG PHÁT TRIỂN vì chưa triển khai tại AI-TECH Center.
- Trang bìa; mục "Những điểm mới trong bản 0.26"; 4.3 (lựa chọn Tự động, quy tắc On-Premises trước, ảnh màn hình mới);
  4.6 (dấu Tự động, dòng khuyến cáo); 8.3 (Trợ lý AI dùng: Tự động); 11 (hàng tự chọn mô hình); 12.1 (3 câu hỏi);
  C.5 (bảng theo loại câu hỏi ở tab AI Tokens).
Đầu vào: TL1 bản 0.25 ĐÃ điền mục lục. Đầu ra: bản 0.26 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v026.py <TL1_v025.docx> <thư mục ra> <ảnh chế độ Tự động.png>"""
import os
import sys

from docx.table import Table

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import insert_picture, new_section, renumber_shots, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE = "06/12/2026"


def tl1(src, dst, shot):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.26, bản dự thảo ngày {DATE} (cập nhật bản 0.25: chế độ Tự động, AI Gateway tự chọn mô hình AI)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 "AI Workspace Web 6.11.30 và AI Platform 6.11.18 nhánh main ngày 30/11/2026 (đã triển khai tại AI-TECH Center "
                 "ngày 30/11/2026), ứng dụng Windows và Android 6.11.30; chế độ Tự động có ở nhánh main ngày 06/12/2026, "
                 "chưa triển khai")
    new_section(doc, "Những điểm mới trong bản 0.25", "Những điểm mới trong bản 0.26",
                "So với bản 0.25, tài liệu bổ sung chế độ Tự động: AI Gateway tự chọn mô hình AI phù hợp với từng câu hỏi, "
                "ưu tiên Tri thức nội bộ và mô hình On-Premises. Chức năng đã hoàn thành nhưng chưa triển khai tại AI-TECH "
                "Center nên được ghi nhãn [[ĐANG PHÁT TRIỂN]]:",
                "So với bản 0.24, các chức năng sau đã chạy",
                "Khung mã nguồn trong câu trả lời",
                [("Lựa chọn Tự động (AI Gateway chọn mô hình) trong danh sách mô hình", "4.3"),
                 ("Dấu Tự động · loại câu hỏi và dòng khuyến cáo dưới câu trả lời", "4.6"),
                 ("Chế độ Tự động cho Trợ lý AI (@ai) trong Trao đổi trực tuyến", "8.3"),
                 ("Thống kê AI Tokens theo loại câu hỏi", "C.5")])

    # ---- 4.3 Chọn mô hình AI
    p = doc.find("Mô hình theo vai trò", "p")
    tpl = doc.find("Danh sách mô hình được lấy trực tiếp từ các máy chủ AI", "p")
    texts = [
        "**Chế độ Tự động** [[ĐANG PHÁT TRIỂN]]. Khi AI Platform của Tổ chức đã cập nhật, đầu danh sách mô hình có lựa chọn "
        "**Tự động (AI Gateway chọn mô hình)**. Với mỗi câu hỏi, AI Gateway nhận ra loại câu hỏi (trò chuyện, hỏi đáp, "
        "hỏi đáp Tri thức nội bộ, lập trình, phân tích, soạn thảo, sáng tác, tóm tắt, dịch thuật, tính toán, thời sự) và độ "
        "khó, rồi chọn mô hình phù hợp trong các mô hình bạn được dùng. Lựa chọn của bạn được giữ cho các câu hỏi sau; muốn "
        "dùng một mô hình cố định thì chọn lại tên mô hình đó.",
        "AI Gateway chọn theo thứ tự ưu tiên của Tổ chức: Tri thức nội bộ và mô hình On-Premises trước. Mô hình On-Clouds "
        "chỉ được chọn khi có đủ hai điều kiện: vai trò của bạn được dùng mô hình On-Clouds, và AI Gateway khuyến cáo (không "
        "có mô hình On-Premises phù hợp, câu hỏi cần tra cứu Internet, hoặc tác vụ khó mà mô hình On-Clouds tốt hơn rõ rệt). "
        "Câu trả lời dùng tài liệu trong Kho hoặc tệp đính kèm luôn chạy trên mô hình On-Premises, để tài liệu nội bộ không "
        "ra khỏi hạ tầng của Tổ chức.",
        "Nếu mô hình được chọn không phản hồi trước khi trả lời, AI Gateway tự chuyển sang một mô hình dự phòng. Ứng dụng "
        "Windows, Android 6.11.30 chưa có lựa chọn Tự động; bản Web có sau khi Tổ chức cập nhật.",
    ]
    last = p
    for text in texts:
        last = doc.para_after(last, tpl, text)
    cap = insert_picture(doc, last, shot, "Chế độ Tự động: AI Gateway nhận ra câu hỏi lập trình, giữ mô hình On-Premises vì "
                         "vai trò Đối tác không được dùng mô hình On-Clouds, và ghi khuyến cáo dưới câu trả lời (dữ liệu mẫu)",
                         14.0, "Ảnh màn hình 8. ")

    # ---- 4.6 Đọc câu trả lời
    t = doc.table("Mô hình và nhãn On-Premises / On-Clouds")
    r = doc.find_row(t, "Mô hình và nhãn On-Premises / On-Clouds")
    r = doc.add_row(t, ["Dấu Tự động · <loại câu hỏi>",
                        "Chỉ có khi bạn chọn chế độ Tự động [[ĐANG PHÁT TRIỂN]]: loại câu hỏi AI Gateway nhận ra, ví dụ "
                        "Tự động · Lập trình. Rê chuột lên dấu để xem lý do chọn mô hình."], like=r, after=r)
    doc.add_row(t, ["Dòng khuyến cáo dưới câu trả lời",
                    "Chế độ Tự động: cho biết vì sao AI Gateway giữ mô hình On-Premises (câu trả lời dùng tài liệu nội bộ, "
                    "hoặc vai trò chưa được dùng mô hình On-Clouds mà AI Gateway khuyến cáo), hoặc đã chuyển sang mô hình "
                    "dự phòng."], like=r, after=r)

    # ---- 8.3 Trợ lý AI dùng
    p = doc.find("Danh sách mô hình theo vai trò cao nhất trong các thành viên của hội thoại", "p")
    doc.para_after(p, p, "Ô **Trợ lý AI dùng** cũng có lựa chọn **Tự động** [[ĐANG PHÁT TRIỂN]]: AI Gateway chọn mô hình cho "
                         "từng câu hỏi @ai theo cùng quy tắc ở mục 4.3, với vai trò cao nhất của hội thoại. Câu hỏi kèm tệp "
                         "đính kèm hoặc trả lời từ Kho luôn dùng mô hình On-Premises.")

    # ---- 11 Những gì sắp có
    t = doc.table("Hệ thống tự chọn On-Premises hay On-Clouds")
    r = doc.find_row(t, "Hệ thống tự chọn On-Premises hay On-Clouds")
    doc.set_cell(t, r, 0, "AI Gateway tự chọn mô hình: nhận ra loại câu hỏi bằng mô hình ngôn ngữ, học từ đánh giá của người "
                          "dùng, hạn mức On-Clouds theo đơn vị (chế độ Tự động theo luật ở mục 4.3)")
    doc.set_cell(t, r, 1, "Chọn mô hình chính xác hơn, cân đối chất lượng, tốc độ và chi phí; dữ liệu nội bộ vẫn giữ trên "
                          "máy chủ của Tổ chức")

    # ---- 12.1 Câu hỏi thường gặp
    t = doc.table("Vì sao tôi không thấy mô hình On-Clouds?")
    r = doc.find_row(t, "Đổi mô hình cho @ai có làm đổi mô hình")
    for q, a in [
        ("Chế độ Tự động có gửi tài liệu nội bộ ra Internet không?",
         "Không. Câu trả lời dùng tài liệu trong Kho hoặc tệp đính kèm luôn chạy trên mô hình On-Premises. Mô hình On-Clouds "
         "chỉ được chọn khi vai trò của bạn được dùng và AI Gateway khuyến cáo (mục 4.3)."),
        ("Vì sao chế độ Tự động chọn mô hình khác với lần trước?",
         "AI Gateway chọn theo loại câu hỏi, độ khó và mô hình đang sẵn sàng trên máy chủ. Muốn dùng một mô hình cố định, "
         "chọn tên mô hình đó thay cho Tự động. Rê chuột lên dấu Tự động để xem lý do (mục 4.6)."),
        ("Dòng Khuyến cáo dưới câu trả lời nghĩa là gì?",
         "Câu hỏi phù hợp hơn với mô hình On-Clouds nhưng vai trò của bạn chưa được dùng, nên AI Gateway giữ mô hình "
         "On-Premises. Nếu công việc thường cần mô hình On-Clouds, liên hệ Quản trị viên."),
    ]:
        r = doc.add_row(t, [q, a], like=r, after=r)

    # ---- C.5 tab AI Tokens
    p = doc.find("Quản trị viên xem toàn Tổ chức và bấm Nạp số liệu cũ", "p")
    doc.para_after(p, p, "Khi Tổ chức dùng chế độ Tự động [[ĐANG PHÁT TRIỂN]], tab AI Tokens có thêm bảng **Chế độ Tự động: theo "
                         "loại câu hỏi** (số lượt, số token On-Premises và On-Clouds theo từng loại câu hỏi), để xem câu hỏi "
                         "nào được chuyển lên mô hình On-Clouds. Cấu hình chế độ Tự động (bật, tắt, mặc định, quy tắc "
                         "On-Clouds, hồ sơ mô hình) xem TL2, mục 8.10.")

    renumber_shots(doc)
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out, shot = sys.argv[1:4]
    os.makedirs(out, exist_ok=True)
    d = tl1(src, os.path.join(out, T1[:-5] + ".src.docx"), shot)
    print("tl1", len(d.changes), "thay đổi")
    for c in d.changes:
        if c != "-":
            print("  -", c)
