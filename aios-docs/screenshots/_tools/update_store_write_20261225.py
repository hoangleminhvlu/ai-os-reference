# -*- coding: utf-8 -*-
"""TL1 0.47, TL2 0.40, TL3 0.21 (25/12/2026): cả 9 Tổ chức chạy AI Platform mới (Bản Doanh nghiệp 6bd5517, Bản Giáo dục 6d059b7):
báo rõ lý do khi Kho Dữ liệu từ chối ghi, cổng đọc từ AIP_PORT; Bản Giáo dục có thêm nhập danh mục đào tạo từ tệp Excel.
Đầu vào: thư mục chứa ba tệp .docx bản trước (ĐÃ điền mục lục). Đầu ra: <thư mục ra>/<tên>.src.docx, sau đó chạy build_toc.py.
    python update_store_write_20261225.py <thư mục bản trước> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import update_aitech_20261222 as base  # noqa: E402
from doc_versioning import blank_para, new_section  # noqa: E402
from update_aitech_20261222 import T1, T2, T3, fix  # noqa: E402

DATE = "25/12/2026"
base.DATE = DATE            # ngày ghi ở trang bìa (hàm start)
ENT = "AI-TECH, TMMJSC, IS-TECH, TOBOIT, AT-GROUP, SATRA, ZODIAC"


def tl1(src, dst):
    doc = base.start(src, "0.47", "0.46", "xóa, tải tệp lên Kho Dữ liệu không được thì báo rõ lý do")
    fix(doc, "AI Platform nhánh main ngày 09/12/2026, đã triển khai tại AI-TECH Center",
        ("ứng dụng iOS, iPadOS, macOS đang build thử, chưa phát hành",
         f"thông báo lý do khi Kho Dữ liệu không cho ghi cần AI Platform nhánh main ngày 24/12/2026 (cả 9 Tổ chức đã có từ ngày {DATE}); "
         "ứng dụng iOS, iPadOS, macOS đang build thử, chưa phát hành"))
    tip = doc.find("Bấm Đồng bộ Kho Tri thức ở đầu trang Kho Dữ liệu để nạp các tệp mới hoặc đã đổi", "tbl")
    doc.note_after(tip, "Lưu ý",
                   f"Không xóa hoặc không tải tệp lên được thì xem lý do trong thông báo (cả 9 Tổ chức đã có từ ngày {DATE}). Máy chủ dữ liệu "
                   "không cho phép ghi vào thư mục: chép lại tên thư mục trong thông báo và gửi Quản trị viên kiểm tra quyền, thử lại nhiều lần "
                   "không có tác dụng. Đã hết dung lượng: xóa bớt tệp không cần hoặc báo Quản trị viên. Kết nối đang gián đoạn: thử lại sau ít "
                   "phút. Khi xóa không được, tệp vẫn còn nguyên và AI vẫn dùng được nội dung của tệp.", blank_template=blank_para(doc))
    t = doc.table("Tôi xóa nhầm tệp?")
    r = doc.find_row(t, "Tôi xóa nhầm tệp?")
    doc.add_row(t, ["Xóa hoặc tải tệp lên báo máy chủ dữ liệu không cho phép ghi?",
                    "Bạn có quyền với Kho trên AI Workspace, nhưng thư mục đó trên máy chủ dữ liệu không cho ghi. Gửi Quản trị viên tên thư mục "
                    "trong thông báo; tệp của bạn vẫn còn nguyên (mục 5.4)."], like=r, after=r)
    new_section(doc, "Những điểm mới trong bản 0.46", "Những điểm mới trong bản 0.47",
                f"Từ ngày {DATE}, AI Platform ở cả 9 Tổ chức cho biết lý do khi không xóa hoặc không tải được tệp lên Kho Dữ liệu, thay cho một "
                "thông báo lỗi chung. Không cần cài lại ứng dụng:",
                "So với bản 0.40, AI Workspace 6.12.21",
                "Tải tài liệu lên Kho trên điện thoại: nút kẹp giấy ở khung AI",
                [("Lý do khi không xóa, không tải tệp lên được: thư mục không cho ghi, hết dung lượng, mất kết nối", "5.4, 12.1")])
    doc.save(dst)
    return doc


def tl2(src, dst):
    doc = base.start(src, "0.40", "0.39", "Bản Doanh nghiệp 6bd5517, Bản Giáo dục 6d059b7 tại cả 9 Tổ chức")
    fix(doc, "Nhánh main iThunder-AI-OS 7fd05e2 (thiết bị tin cậy, PR #18",
        ("từ ngày 22/12/2026, đã có cả ba chức năng này",
         f"từ ngày 22/12/2026, đã có cả ba chức năng này. Từ ngày {DATE}, 7 Tổ chức Bản Doanh nghiệp chạy 6bd5517 (cổng đọc từ AIP_PORT, PR "
         "#20; báo lý do khi Kho Dữ liệu từ chối ghi, PR #21), VLU-CNTT, VLSC chạy 6d059b7 (iThunder-AI-OS-EDU PR #8 đến #11), bản Web giữ "
         "6.12.21 (mục 7.5, 9.4)"))
    t = doc.table("Giao diện lắng nghe của uvicorn")
    r = doc.find_row(t, "Giao diện lắng nghe của uvicorn")
    doc.set_cell(t, r, 0, "AIP_BIND_HOST, AIP_PORT, API_DOCS_ENABLED", code=True)
    doc.set_cell(t, r, 1, "Giao diện và cổng lắng nghe của uvicorn (AIP_PORT có từ 6bd5517, 5ced9a4; đổi khi một máy chủ chạy nhiều AI Platform, "
                          "nginx phải trỏ đúng cổng); bật /docs (mặc định tắt)")
    doc.set_cell(t, r, 2, "0.0.0.0, 8088, false", code=True)
    t = doc.table("LOGIN_LOCK_MINUTES, EMAIL_REQUEST_MAX_PER_IP")        # Phụ lục C
    doc.set_cell(t, doc.find_row(t, "AIP_BIND_HOST, API_DOCS_ENABLED"), 1, "AIP_BIND_HOST, AIP_PORT, API_DOCS_ENABLED")
    fix(doc, "Mã nguồn ai-platform (AI Platform 6.11.18), ai-work",
        ("(ai-workspace PR #40, #41)", "(ai-workspace PR #40, #41), cổng AIP_PORT và báo lý do khi Kho Dữ liệu từ chối ghi (iThunder-AI-OS PR #20, #21)"))
    p = doc.find("Kho Dữ liệu Cá nhân có thể nằm trên máy chủ dữ liệu iThunderClouds của người dùng", "p")
    q = doc.para_after(p, p, "Quyền trên Kho Cá nhân qua SSHFS: AI Platform đăng nhập máy chủ dữ liệu bằng chính tài khoản của người dùng. Tùy chọn "
                             "uid, gid của sshfs chỉ đổi chủ sở hữu hiển thị ở máy AI Platform (mọi thư mục trông như của tài khoản chạy AI "
                             "Platform); máy chủ dữ liệu vẫn xét quyền thật. Vì vậy thư mục trên máy chủ dữ liệu phải thuộc người dùng và chủ sở hữu "
                             "có đủ quyền rwx. Xóa tệp là chuyển vào .Trash, cần quyền ghi ở cả thư mục đang chứa tệp lẫn .Trash.")
    doc.para_after(q, p, "Khi Kho từ chối ghi, xóa và tải tệp lên trả mã lỗi kèm lý do (từ 6bd5517, 6d059b7; bản cũ hơn chỉ trả 500): 403 máy chủ dữ "
                         "liệu không cho ghi, nêu thư mục trong Kho; 507 hết dung lượng hoặc hạn mức; 503 mất kết nối tới Kho; 500 lỗi khác. Tệp và "
                         "tri thức giữ nguyên, thông báo không chứa đường dẫn máy chủ; chi tiết nằm trong nhật ký [Data Store].")
    box = doc.find("Kết quả ngày 22/12/2026 tại cả 9 Tổ chức", "tbl")
    doc.note_after(box, "Lưu ý",
                   f"Cập nhật đêm 24 rạng sáng {DATE} tại cả 9 Tổ chức. Bản Doanh nghiệp từ 7fd05e2 lên 6bd5517, thay 4 tệp: aiplatform.py, "
                   f"config.py, idc_aiplatform_start.sh, scripts/start_aiplatform.sh ({ENT}). Bản Giáo dục từ 5ced9a4 lên 6d059b7, thay "
                   "aiplatform.py (VLU-CNTT, VLSC). .env và bản Web không đổi, CSDL không đổi. Tại mỗi hệ thống: đối chiếu mã đang chạy trước khi "
                   "thay, sao lưu, khởi động lại (9 đến 19 giây), có tự quay lui khi lỗi. Sau khi cập nhật: trang Web và /api/org/info trả lời "
                   "đúng, API cần đăng nhập trả 401, kết nối SSHFS còn đủ, nhật ký không có lỗi mới. Chưa thử xóa, tải tệp lên bằng tài khoản "
                   "người dùng thật.", blank_template=blank_para(doc))
    t = doc.table("tests/identity/test_22_data_metadata.py")
    r = doc.find_row(t, "tests/identity/test_22_data_metadata.py")
    doc.add_row(t, ["tests/identity/test_24_store_write_denied.py", "Đạt (24/12/2026)",
                    "Xóa, tải lên khi thư mục không cho ghi (quyền thật của hệ tệp), hết dung lượng, mất kết nối (giả lập); tệp còn nguyên, không để "
                    "lại tệp tạm. Chưa thử trên kết nối SSHFS thật"], like=r, after=r)
    t = doc.table("client_max_body_size nhỏ")
    r = doc.find_row(t, "Tải tệp lớn thất bại")
    doc.add_row(t, ["Xóa hoặc tải tệp lên Kho báo máy chủ dữ liệu không cho phép ghi (403)",
                    "Thư mục trên máy chủ dữ liệu thuộc tài khoản khác, hoặc chủ sở hữu thiếu quyền ghi, quyền vào thư mục",
                    "Trên máy chủ dữ liệu, xem chủ và quyền của đúng thư mục nêu trong thông báo (ls -ld); lưu lại quyền cũ rồi trả thư mục về người "
                    "dùng (chown), thêm u+rwx nếu thiếu. Không sửa bằng tùy chọn uid, gid của sshfs (mục 7.5)"], like=r, after=r)
    new_section(doc, "Những điểm mới trong bản 0.39", "Những điểm mới trong bản 0.40",
                f"Từ ngày {DATE}, cả 9 Tổ chức chạy AI Platform mới: Bản Doanh nghiệp 6bd5517, Bản Giáo dục 6d059b7; bản Web giữ 6.12.21:",
                "Giao diện AI Workspace 6.12.11 được sắp xếp lại",
                "Metadata từng tệp theo mẫu (Dublin Core, Công văn đến / đi",
                [("Mã lỗi kèm lý do khi Kho Dữ liệu từ chối ghi; quyền thư mục của Kho Cá nhân qua SSHFS; cách xử lý", "7.5, 11.1, 11.3"),
                 ("Biến AIP_PORT; kết quả cập nhật tại cả 9 Tổ chức", "5.2, 9.4, Phụ lục C")])
    doc.save(dst)
    return doc


def tl3(src, dst):
    doc = base.start(src, "0.21", "0.20", "Bản Giáo dục 6d059b7 tại VLU-CNTT, VLSC; nhập danh mục đào tạo từ tệp Excel")
    fix(doc, "Từ 13/12/2026: AI Platform và AI Workspace Bản Giáo dục, kho mã nguồn riêng",
        ("hiện chạy AI Platform Bản Giáo dục 94b8b69 và bản Web 6.12.21 (triển khai ngày 22/12/2026)",
         "hiện chạy AI Platform Bản Giáo dục 6d059b7 (cập nhật ngày 24/12/2026) và bản Web 6.12.21 (triển khai ngày 22/12/2026)"),
        ("VLSC cũng chạy AI Platform Bản Giáo dục 94b8b69 từ ngày 22/12/2026",
         "VLSC cũng chạy AI Platform Bản Giáo dục từ ngày 22/12/2026 (hiện là 6d059b7)"))
    fix(doc, "nhưng chưa nhập danh mục đào tạo (mục 5.2) nên chưa có Lớp HP",
        ("VLSC chạy Bản Giáo dục 94b8b69 từ ngày 22/12/2026", "VLSC chạy Bản Giáo dục từ ngày 22/12/2026"))
    p = doc.find("VLSC được cập nhật từ 4253051", "p")
    doc.para_after(p, p, "[[ĐÃ CÓ]] Đêm 24/12/2026, VLU-CNTT và VLSC được cập nhật lên AI Platform Bản Giáo dục 6d059b7; bản Web, .env không đổi. Bản này "
                         "báo rõ lý do khi không xóa, không tải tệp lên Kho Dữ liệu được (TL1, mục 5.4; TL2, mục 7.5), đọc cổng từ AIP_PORT và có công "
                         "cụ nhập danh mục đào tạo từ tệp Excel (mục 5.2). Sau khi cập nhật: /api/org/info trả edition = edu, API cần đăng nhập trả "
                         "401, nhật ký không có lỗi mới. Chưa thử bằng tài khoản người dùng thật.")
    a = doc.find("Kết quả nhập tại VLU-CNTT ngày 07/12/2026, mỗi bước chạy thử rồi mới ghi", "p")
    last = doc.para_after(a.getprevious() if doc.text_of(a.getprevious()) else a, a,
                          "Trường không có AI-LMS nhập danh mục từ tệp Excel mẫu (học kỳ, môn học, chương trình, khung chương trình, môn mở, Lớp HP, "
                          "thời khóa biểu, môn tương đương, danh sách lớp): python scripts/edu/import_excel.py <tệp.xlsx> --report <báo cáo>. Script "
                          "kiểm tra từng dòng và chỉ báo cáo; còn dòng lỗi thì không ghi gì. Hết lỗi, thêm --apply --org-id <ORGID> để ghi, rồi chạy "
                          "provision_classes.py như trên. Đã thử với dữ liệu mẫu, chưa nhập dữ liệu thật của trường nào.")
    assert last is not None
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    for f, name in ((tl1, T1), (tl2, T2), (tl3, T3)):
        d = f(os.path.join(src, name), os.path.join(out, name[:-5] + ".src.docx"))
        print(f.__name__, len(d.changes), "thay đổi")
