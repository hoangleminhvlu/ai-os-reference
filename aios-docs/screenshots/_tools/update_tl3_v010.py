# -*- coding: utf-8 -*-
"""TL3 bản 0.10 (09/12/2026): AI Workspace 6.12.9 và gói triển khai dùng chung (iThunder-AI-OS main c6a5060, ai-workspace
main 8e47a30), đã triển khai ngày 09/12/2026. Tại VLU-CNTT: AI Platform 52eabe7 có mã chạy giống main (không cần cài lại),
bản Web cập nhật lên 8e47a30 và mở lại (WEB_APP_ACCESS) trong thời gian đăng ký học phần Học kỳ 252.
- Trang bìa; hộp Lưu ý đầu tài liệu; hộp Lưu ý 1.1 (ứng dụng 6.12.9 nhập địa chỉ AI Gateway, bản Web mở tới 20/12); 1.4 (bỏ
  lỗi F5 đã sửa, bản Web đóng mặc định); 5.1 (gói triển khai 6.12.9 giữ EDITION).
Đầu vào: TL3 bản 0.9 ĐÃ điền mục lục. Đầu ra: bản 0.10 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v010.py <TL3_v09.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE, VER = "09/12/2026", "6.12.9"
GW = "https://ai-tech.vlu.edu.vn"


def tl3(src, dst):
    doc = Doc(src)
    from doc_versioning import unfill_toc
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.10, bản dự thảo ngày {DATE} (cập nhật bản 0.9: ứng dụng Windows, Android {VER} nhập địa chỉ AI Gateway, "
                 "bản Web đóng mặc định, gói triển khai dùng chung)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 f"AI Platform và AI Workspace nhánh main ngày {DATE} (iThunder-AI-OS c6a5060, ai-workspace 8e47a30; đã gồm "
                 "Bản Giáo dục: iThunder-AI-OS PR #13, ai-workspace PR #27, #30), Bản Giáo dục EDITION=edu. Tại Khoa Công nghệ "
                 f"Thông tin (VLU-CNTT, {GW}): AI Platform triển khai ngày 07/12/2026 (52eabe7, mã chạy giống nhánh main), bản "
                 f"Web cập nhật ngày {DATE}. AI-TECH Center và các Tổ chức khác chạy Bản Doanh nghiệp; ứng dụng Windows, "
                 f"Android {VER} dùng chung cho mọi Tổ chức")

    box = doc.find("Từ ngày 07/12/2026, Bản Giáo dục chạy dùng thử tại AI Gateway", "tbl")
    doc.set_note(box,
                 f"Từ ngày 07/12/2026, Bản Giáo dục chạy dùng thử tại AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, {GW}) "
                 "để người dùng đánh giá, nên các chức năng ở chương 1 đến 4 mang nhãn [[ĐÃ CÓ]]. Từ ngày 08/12/2026, một mã "
                 "nguồn và một ứng dụng AI Workspace cho mọi Tổ chức, chỉ khác biến EDITION (mục 5.1). Ngày "
                 f"{DATE}, mọi Tổ chức cập nhật lên bản {VER}: ứng dụng nhập địa chỉ AI Gateway, bản Web đóng mặc định (mục "
                 "1.1, 1.4); góp ý trong thời gian đánh giá vẫn có thể làm thay đổi giao diện. DevOps Lab (mục 2.7, 3.7, 5.3) "
                 "và chuyển đổi tệp, lịch sử từ AI-LMS (mục 5.4 đến 5.7) giữ nhãn [[ĐANG PHÁT TRIỂN]]: đã kiểm thử tự động và "
                 "thử với dữ liệu mẫu, chưa chạy trên máy chủ Lab và máy chủ tệp AI-LMS thật.")

    box = doc.find("Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin", "tbl")
    doc.set_note(box,
                 f"Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, {GW}) ngày "
                 "07/12/2026, có dữ liệu đào tạo thật: danh mục từ AI-LMS và Lớp HP, người học của Học kỳ 252 (mục 5.2). Đăng "
                 "ký học phần Học kỳ 252 (mục 2.2) mở từ 17:02 ngày 07/12/2026 đến 23:59 ngày 20/12/2026. Các Tổ chức khác, kể "
                 f"cả AI-TECH Center, chạy Bản Doanh nghiệp. Dùng ứng dụng Windows, Android **{VER}** (trang phát hành "
                 "https://github.com/hoangleminhvlu/ai-workspace/releases/latest): lần đầu mở, nhập địa chỉ AI Gateway của "
                 f"Khoa ({GW}) rồi đăng nhập; mục Lớp Học phần có ngay trong ứng dụng, không có ứng dụng riêng cho Bản Giáo "
                 f"dục. Từ ngày {DATE}, bản Web của các Tổ chức đóng lại; Khoa CNTT vẫn mở bản Web trong thời gian đăng ký học "
                 "phần (tới 20/12/2026), sau đó dùng ứng dụng như các Tổ chức khác.")

    p = doc.find("Mục Lớp Học phần có trên bản Web và ứng dụng Windows, Android từ bản 6.12.8", "p")
    doc.set_para(p,
                 "Mục Lớp Học phần có trên ứng dụng Windows, Android từ bản 6.12.8 (bản hiện hành "
                 f"{VER}) và trên bản Web khi Tổ chức mở bản Web, chỉ hiện khi AI Gateway của Tổ chức bật Bản Giáo dục; Tổ "
                 "chức khác không thấy mục này, mở thẳng địa chỉ /edu cũng quay về trang chủ. Bản Web cập nhật ngày "
                 f"{DATE} đã sửa lỗi trang trắng khi tải lại (F5) trang một Lớp Học phần.", note="1.4: ứng dụng, bản Web")

    p = doc.find("Từ ngày 08/12/2026, Bản Giáo dục nằm trong nhánh main", "p")
    doc.para_after(p, p,
                   f"Ngày {DATE}, các Tổ chức được cập nhật bằng gói triển khai dùng chung (TL2, mục 9.4). Gói AI Platform "
                   "nhận ra bản đang chạy, không sửa .env nên EDITION giữ nguyên; bản 52eabe7 của VLU-CNTT có mã chạy giống "
                   "nhánh main nên không cần cài lại. Gói Web giữ API_GATEWAY_URL của Tổ chức; bản Web đóng mặc định, chạy với "
                   "WEB_APP=open để ghi WEB_APP_ACCESS: true vào index.html khi Tổ chức giáo dục cần sinh viên dùng trình "
                   "duyệt (ví dụ trong thời gian đăng ký học phần), chạy lại không có WEB_APP=open để đóng.")
    doc.changes.append("5.1: gói triển khai 6.12.9")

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
