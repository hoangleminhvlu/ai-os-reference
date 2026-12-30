# -*- coding: utf-8 -*-
"""TL3 "Hướng dẫn Bản Giáo dục" bản 0.1 (06/12/2026): tài liệu RIÊNG cho Bản Giáo dục (EDITION=edu) của iThunder AI OS,
dựng từ khung định dạng của TL2 (trang bìa, kiểu tiêu đề, bảng, hộp Lưu ý, ảnh màn hình); nội dung TL2 bị bỏ hết.
Ảnh màn hình: screenshots/tl3_*.png, DỮ LIỆU MẪU (mock_edu.py + shots_edu.cjs), không có dữ liệu thật.
Đầu ra chưa điền mục lục: <thư mục ra>/<tên>.src.docx; sau đó chép vào _tools/toc_work/ và chạy build_toc.py TL3.
    python build_tl3.py <TL2.docx> <thư mục ra>"""
import copy
import os
import sys

from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from docx.table import Table  # noqa: E402
from doc_versioning import blank_para, clone_heading, clone_table, insert_picture, note_plain, renumber_shots, unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc"
SHOTS = os.path.join(HERE, "..")
DATE = "06/12/2026"
DEV = "[[ĐANG PHÁT TRIỂN]]"

# ------------------------------------------------------------------ nội dung
# ("h1", tiêu đề) ("h2", tiêu đề) ("p", đoạn) ("ul", [ý]) ("steps", [bước]) ("t2"|"t3"|"t4", [tiêu đề cột], [[ô]])
# ("note", "Lưu ý"|"Cảnh báo"|"Mẹo", đoạn) ("shot", tệp, chú thích) ("code", [dòng])
CONTENT = [
    ("h1", "1. Tổng quan Bản Giáo dục"),
    ("h2", "1.1. Bản Giáo dục là gì?"),
    ("p", f"{DEV} Bản Giáo dục & Nghiên cứu (EDU) là một phiên bản của iThunder AI OS, bật bằng biến **EDITION=edu** trên "
          "AI Platform. Bản này đưa các chức năng của hệ thống AI-LMS cũ (Flask) vào AI OS và AI Workspace: Lớp Học phần theo "
          "Học kỳ, đăng ký học phần, thời khóa biểu, bài tập và chấm AI, thi / kiểm tra, tốt nghiệp, thực tập, DevOps Lab. Mọi "
          "chức năng dùng chung đăng nhập PassCode + FaceID, Kho Dữ liệu, Kho Tri thức, Trao đổi trực tuyến và Máy chủ AI của "
          "AI OS; Bản Doanh nghiệp dùng cùng mã nguồn nhưng không hiện mục Giáo dục."),
    ("p", "Mỗi Lớp Học phần là một phân vùng iDragonCloud (nhánh ou=Classes) có Kho Dữ liệu, Kho Tri thức và Nhóm Trao đổi "
          "trực tuyến riêng; mỗi Môn học có Kho Môn (nhánh ou=Courses) dùng chung cho mọi lớp của môn. Danh mục Học kỳ, Môn, "
          "Lớp, Thời khóa biểu và các bài tập, ca thi, hồ sơ tốt nghiệp lưu trong PostgreSQL (bảng iAIP_edu_*)."),
    ("note", "Lưu ý", "Tài liệu mô tả mã nguồn nhánh edu-edition ngày 06/12/2026 (iThunder-AI-OS PR #13, ai-workspace PR #27), "
                      "CHƯA triển khai cho người dùng. Ảnh màn hình dùng dữ liệu mẫu: tên người, mã sinh viên, máy chủ Lab đều "
                      "là giả lập."),
    ("h2", "1.2. Vai trò và quyền"),
    ("t2", ["Vai trò", "Làm được"], [
        ["Sinh viên (SV)", "Xem lớp và thời khóa biểu của mình; đăng ký học phần trong thời hạn; nộp bài tập; dự thi; đề xuất đề "
                           "tài tốt nghiệp, đăng ký thực tập; dùng DevOps Lab của môn đang học."],
        ["Giảng viên (GV) của lớp", "Giao bài tập, chấm AI và chấm tay, tạo ca thi, bảng điểm của lớp mình; hướng dẫn tốt "
                                    "nghiệp, chấm Hội đồng khi được phân công; DevOps Lab của môn; xem Lưu trữ AI-LMS của môn."],
        ["Người giám sát môn", "Quản lý mọi lớp của môn trong học kỳ: sĩ số, xếp lớp, phân công GV, giao bài chung; quản lý "
                               "Tốt nghiệp / Thực tập khi môn là môn tốt nghiệp / thực tập."],
        ["Trưởng Bộ môn", "Như người giám sát với mọi môn của Bộ môn (vai trò manager gắn Bộ môn, vd. manager:CNDL); xem lưu "
                          "trữ Tốt nghiệp toàn Khoa."],
        ["Quản trị đào tạo", "Vai trò trong EDU_ADMIN_ROLES (mặc định admin): học kỳ, thời hạn đăng ký, Bộ môn, Máy chủ Lab, mọi "
                             "lớp; sửa dữ liệu của học kỳ đã lưu trữ."],
        ["Người hướng dẫn doanh nghiệp", "Tài khoản đối tác: duyệt SV vào Xưởng thực tập, xác nhận hoàn thành, nhận xét."],
    ]),
    ("h2", "1.3. Học kỳ, Môn học và Lớp Học phần"),
    ("p", "Mã Học kỳ gồm hai số cuối năm học bắt đầu và số thứ tự học kỳ, vd. **261** là Học kỳ 1 năm học 2026–2027. Mã Lớp "
          "Học phần là <Học kỳ>_<Mã môn>_<Nhóm>: **261_71ITDS30203_01** là lớp lý thuyết 01, **261_71ITDS30203_0101** là nhóm "
          "thực hành 01 của lớp 01. Học kỳ có các trạng thái:"),
    ("t2", ["Trạng thái", "Ý nghĩa"], [
        ["Lập kế hoạch, Mở đăng ký", "Chuẩn bị danh mục; SV chỉ đăng ký trong thời hạn Quản trị đào tạo nhập."],
        ["Đang dạy", "Học kỳ hiện hành: bài tập, thi, DevOps Lab hoạt động."],
        ["Đã kết thúc", "Đóng đăng ký, không xây DevOps mới; vẫn xem được."],
        ["Lưu trữ", "Chỉ đọc: Tốt nghiệp / Thực tập không sửa được (trừ Quản trị đào tạo)."],
    ]),
    ("h2", "1.4. Mở trang Lớp Học phần"),
    ("p", "Trên AI Workspace, bấm **Lớp Học phần** ở thanh bên trái. Chọn học kỳ ở góc trên bên phải; các thẻ hiện theo vai trò:"),
    ("t2", ["Thẻ", "Ai thấy"], [
        ["Lớp của tôi, Thời khóa biểu, Tốt nghiệp, Thực tập, DevOps Lab", "Mọi người dùng được dùng chức năng đào tạo"],
        ["Đăng ký học phần", "Sinh viên"],
        ["Quản lý lớp", "Người giám sát môn, Trưởng Bộ môn, Quản trị đào tạo"],
        ["Lưu trữ AI-LMS", "GV, người giám sát, Trưởng Bộ môn, Quản trị đào tạo"],
        ["Quản trị đào tạo", "Quản trị đào tạo"],
    ]),

    ("h1", "2. Dành cho Sinh viên"),
    ("h2", "2.1. Lớp của tôi"),
    ("p", "Thẻ **Lớp của tôi** liệt kê các Lớp HP của bạn trong học kỳ: lịch học, phòng, tuần học. Mỗi lớp có ba nút: **Bài tập, "
          "thi, điểm** (trang lớp), **Nhóm trao đổi** (nhóm chat của lớp, có Trợ lý AI) và **Kho Dữ liệu** (tài liệu của lớp)."),
    ("shot", "tl3_01_my_classes.png", "Lớp của tôi (sinh viên, dữ liệu mẫu)"),
    ("h2", "2.2. Đăng ký học phần"),
    ("p", "Trong thời hạn đăng ký, thẻ **Đăng ký học phần** hiện các môn mở trong học kỳ cho khóa của bạn. Có hai cách:"),
    ("steps", ["Tự đăng ký Lớp HP: mở môn, chọn lớp lý thuyết (và nhóm thực hành nếu môn có), bấm **Đăng ký lớp đã chọn**. "
               "Lớp còn chỗ thì nhận ngay; đủ sĩ số thì đóng.",
               "Đăng ký Môn: bấm **Đăng ký Môn (chờ xếp lớp)**; người quản lý môn xếp bạn vào một lớp sau.",
               "Đổi lớp: chọn lớp khác rồi đăng ký lại (lớp cũ được rút trong cùng thao tác). Rút môn: bấm **Rút môn**."]),
    ("ul", ["Hệ thống chặn lớp trùng lịch với lớp bạn đã có, lớp không dành cho khóa của bạn, lớp chưa có sĩ số.",
            "Sau khi đăng ký, bạn được thêm vào phân vùng, Kho Dữ liệu và Nhóm trao đổi của lớp."]),
    ("shot", "tl3_02_register.png", "Đăng ký học phần: chọn lớp lý thuyết và nhóm thực hành"),
    ("h2", "2.3. Thời khóa biểu"),
    ("p", "Thẻ **Thời khóa biểu** hiện lịch theo tuần (nút trước / sau, **Tuần này**) hoặc cả học kỳ."),
    ("shot", "tl3_03_timetable.png", "Thời khóa biểu theo tuần"),
    ("h2", "2.4. Nộp bài tập"),
    ("steps", ["Mở **Bài tập, thi, điểm** của lớp. Thẻ **Bài tập** hiện bài đã giao, hạn nộp, tệp đề (**Xem yêu cầu**).",
               "Chọn tệp (tối đa 10 tệp, mỗi tệp 20 MB; .ipynb, .py, .pdf, .docx, .zip, …), ghi chú nếu cần, bấm **Nộp bài**.",
               "Trước hạn bạn có thể **Nộp lại** (giữ hoặc thay tệp) hoặc **Rút bài**; bài đã có điểm thì không rút được."]),
    ("p", "Bài nộp lưu riêng: SV khác và Trợ lý AI của nhóm lớp không đọc được. Điểm và nhận xét chỉ hiện khi GV **Công bố "
          "điểm**. Quá hạn thì không nộp được, trừ khi GV cho phép nộp trễ (bài được đánh dấu Trễ hạn)."),
    ("shot", "tl3_06_student_assignment.png", "Bài tập của sinh viên sau khi nộp"),
    ("h2", "2.5. Thi / Kiểm tra"),
    ("p", "Thẻ **Thi / Kiểm tra** của lớp hiện các ca thi. Đề chỉ tải được trong giờ thi, từ mạng (IP) được phép, sau khi bấm "
          "**Bắt đầu**; ca thi bắt buộc điểm danh thì giám thị phải điểm danh bạn trước. Thi trắc nghiệm: chọn đáp án rồi **Nộp "
          "bài**; thi tự luận: nộp tệp, được nộp thêm trong thời gian gia hạn. Bạn không thấy đáp án; điểm hiện khi GV công bố."),
    ("h2", "2.6. Tốt nghiệp và Thực tập"),
    ("ul", ["Tốt nghiệp: khi học lớp môn tốt nghiệp, đề xuất đề tài (chuyên ngành, tên, tóm tắt) và chọn GVHD; GVHD nhận hoặc "
            "từ chối. Sau khi được nhận: đăng ký khung giờ Bảo vệ giữa kỳ, nộp hồ sơ; xem điểm GVHD, Hội đồng, Tốt nghiệp khi "
            "kết quả được công bố.",
            "Thực tập: khi học lớp môn thực tập, đăng ký một Xưởng thực tập (rút được khi chưa duyệt); doanh nghiệp duyệt và "
            "xác nhận; GV lớp chấm và công bố điểm. Nộp báo cáo ở cùng thẻ."]),
    ("h2", "2.7. DevOps Lab"),
    ("p", "Thẻ **DevOps Lab** hiện các máy chủ Lab của môn bạn học. Bấm **Xây DevOps** để có một môi trường Code-Server và "
          "JupyterLab riêng, gắn Kho cá nhân (iDragonCloud). Khi trạng thái là **Đang chạy**, bấm liên kết **Code-Server** "
          "hoặc **JupyterLab**; mật khẩu là PassCode đăng nhập của bạn (trang web không bao giờ hiện PassCode)."),
    ("shot", "tl3_10_devops.png", "DevOps của tôi: một DevOps đang chạy trên Phòng Lab 1 (máy chủ giả lập)"),

    ("h1", "3. Dành cho Giảng viên"),
    ("h2", "3.1. Trang lớp"),
    ("p", "Từ **Lớp của tôi**, bấm **Bài tập, thi, điểm** để mở trang lớp gồm ba thẻ **Bài tập**, **Thi / Kiểm tra**, **Bảng "
          "điểm**. GV lớp lý thuyết quản lý cả các nhóm thực hành của lớp mình."),
    ("shot", "tl3_04_assignments.png", "Trang lớp của GV: danh sách bài tập"),
    ("h2", "3.2. Giao bài tập"),
    ("steps", ["Bấm **Giao bài tập**. Nhập tên, mô tả, thành phần điểm (Thực hành, Giữa kỳ, Báo cáo đồ án, Thi cuối kỳ), "
               "thang điểm, hệ số, thời gian mở / hạn nộp, cho phép nộp trễ.",
               "Nhập **Rubric** (tiêu chí và điểm) để chấm AI theo cùng tiêu chí; đính kèm tệp đề nếu có.",
               "Chọn lớp (người giám sát môn chọn được nhiều lớp của môn), lưu ở trạng thái Nháp hoặc **Đã giao**."]),
    ("h2", "3.3. Chấm AI và duyệt điểm"),
    ("p", "Bấm **Bài nộp, chấm điểm** của một bài tập. **Chấm AI bài chưa chấm** gửi từng bài (đọc cả .ipynb và nội dung tệp "
          ".zip) cùng rubric tới Máy chủ AI; kết quả gồm điểm từng tiêu chí, nhận xét và mô hình đã dùng. Mô hình được dặn không "
          "làm theo chỉ dẫn nằm trong bài nộp. AI Tokens tính cho GV bấm chấm."),
    ("ul", ["Điểm AI chỉ là gợi ý: GV bấm **Nhận điểm AI** hoặc sửa điểm, viết nhận xét, rồi **Lưu điểm, nhận xét**.",
            "SV chỉ thấy điểm khi GV bấm **Công bố điểm** trên thẻ bài tập.",
            "**Chấm AI lại** chạy lại cho các bài đã chọn (vd. sau khi sửa rubric)."]),
    ("shot", "tl3_05_ai_grade.png", "Bài nộp và điểm AI gợi ý theo từng tiêu chí (mô hình chấm giả lập)"),
    ("h2", "3.4. Thi / Kiểm tra"),
    ("p", "Thẻ **Thi / Kiểm tra** → **Tạo ca thi**: hình thức (trắc nghiệm có đáp án, hoặc tự luận / nộp tệp), thời gian, gia "
          "hạn nộp, dải IP được phép, giám thị, bắt buộc điểm danh. Thêm các mã đề (tệp đề, đáp án trắc nghiệm) rồi chuyển "
          "sang **Đã xếp lịch**. Trong ca thi: **Danh sách thi, chấm điểm** để điểm danh, xem bài, chấm (trắc nghiệm tự chấm, tự "
          "luận chấm AI hoặc chấm tay), sau đó **Công bố điểm**."),
    ("shot", "tl3_07_exams.png", "Ca thi cuối kỳ hai mã đề, giới hạn IP, bắt buộc điểm danh"),
    ("h2", "3.5. Bảng điểm"),
    ("p", "Thẻ **Bảng điểm** tổng hợp điểm các bài tập, ca thi theo thành phần và trọng số của môn (mặc định Thực hành 30, Giữa "
          "kỳ 20, Báo cáo 20, Thi cuối kỳ 30); bài quá hạn chưa nộp tính 0. GV nhập tay điểm thành phần khi cần và tải CSV."),
    ("shot", "tl3_08_gradebook.png", "Bảng điểm của lớp"),
    ("h2", "3.6. Hướng dẫn tốt nghiệp và Hội đồng"),
    ("p", "Thẻ **Tốt nghiệp** hiện các đề tài SV đề xuất bạn làm GVHD: **Nhận** hoặc **Từ chối** (kèm lý do), nhập **Điểm GVHD** "
          "và nhận xét. Thành viên Hội đồng nhập phiếu chấm theo tiêu chí của học kỳ. SV không thấy điểm từng thành viên."),
    ("h2", "3.7. DevOps Lab của môn"),
    ("p", "Ở thẻ **DevOps Lab**, mục *DevOps Lab của môn*: gán máy chủ Lab cho môn, xem trạng thái DevOps của từng SV, chọn SV "
          "để **Xây** hoặc **Xóa** hàng loạt. DevOps không tự bị xóa khi hết học kỳ."),
    ("h2", "3.8. Lưu trữ AI-LMS"),
    ("p", "Thẻ **Lưu trữ AI-LMS** (chỉ đọc) chứa tệp chuyển từ AI-LMS của các môn bạn đã dạy ở bất kỳ học kỳ nào: thư mục bài làm "
          "và đồ án của SV (Sinh viên/<uidNumber>, Projects), đề thi và bài thi, thực tập. Bấm thư mục để mở, bấm biểu tượng tải "
          "để tải tệp; mỗi lần tải được ghi nhật ký. Tài liệu giảng dạy cũ nằm trong Kho Môn, thư mục AI-LMS."),
    ("shot", "tl3_11_archive.png", "Lưu trữ AI-LMS: bài làm của một SV theo môn"),

    ("h1", "4. Quản lý môn và đào tạo"),
    ("h2", "4.1. Quản lý lớp"),
    ("p", "Người giám sát môn, Trưởng Bộ môn và Quản trị đào tạo dùng thẻ **Quản lý lớp**: chọn môn để sửa sĩ số và trạng thái "
          "từng Lớp HP, xem danh sách, xếp SV đăng ký Môn vào lớp (tự chia vào lớp còn nhiều chỗ hoặc chọn lớp), xếp SV theo mã "
          "định danh, duyệt đăng ký giảng dạy, phân công GV và người giám sát."),
    ("shot", "tl3_12_manage.png", "Quản lý lớp của một môn"),
    ("h2", "4.2. Quản lý Tốt nghiệp"),
    ("p", "Mục *Quản lý Tốt nghiệp của học kỳ* (người quản lý môn tốt nghiệp): **Cấu hình học kỳ** (môn tốt nghiệp, chuyên ngành, "
          "tiêu chí và trọng số, khung giờ giữa kỳ, thời hạn), **Tạo hồ sơ** thay SV, **Tạo Hội đồng** và xếp hồ sơ, **Công bố "
          "kết quả**, **Tải CSV**. Mặc định như AI-LMS: Điểm Tốt nghiệp = 75% Hội đồng + 25% GVHD; điểm Hội đồng là trung bình "
          "các thành viên theo Đề tài 20, Kỹ thuật 30, Kết quả 30, Trình bày / Vấn đáp 20."),
    ("shot", "tl3_09_graduation.png", "Tốt nghiệp: GVHD và người quản lý của học kỳ"),
    ("h2", "4.3. Quản lý Thực tập"),
    ("p", "Người quản lý môn thực tập tạo Xưởng thực tập (đơn vị, mô tả, thời gian, sức chứa, người hướng dẫn doanh nghiệp). Người "
          "hướng dẫn doanh nghiệp duyệt SV, xác nhận hoàn thành và nhận xét (không chấm điểm); GV lớp Thực tập chấm và công bố."),
    ("h2", "4.4. Quản trị đào tạo"),
    ("ul", ["**Học kỳ và thời hạn đăng ký**: trạng thái, ngày bắt đầu / kết thúc đăng ký; chưa nhập ngày thì chưa mở đăng ký.",
            "**Môn học theo Bộ môn**: gán Bộ môn để Trưởng Bộ môn quản lý (gán hàng loạt bằng scripts/edu/departments.py).",
            "**Máy chủ Lab** (thẻ DevOps Lab): thêm máy chủ, **Kiểm tra**, sức chứa; danh sách DevOps của học kỳ đã kết thúc để "
            "xóa hàng loạt.",
            "Học kỳ chuyển sang **Lưu trữ** thì Tốt nghiệp / Thực tập của học kỳ đó chỉ đọc với mọi người trừ Quản trị đào tạo."]),
    ("shot", "tl3_13_admin.png", "Quản trị đào tạo: học kỳ, thời hạn đăng ký, Bộ môn"),

    ("h1", "5. Cài đặt và chuyển đổi từ AI-LMS"),
    ("h2", "5.1. Bật Bản Giáo dục"),
    ("p", "Trên máy chủ AI Platform của Tổ chức giáo dục (vd. AI OS riêng của Khoa), thêm vào .env rồi khởi động lại AI Platform. "
          "Bảng iAIP_edu_* tự tạo khi dùng lần đầu."),
    ("t2", ["Biến", "Ý nghĩa"], [
        ["EDITION=edu", "Bật Bản Giáo dục (mặc định enterprise)"],
        ["EDU_ADMIN_ROLES, EDU_READ_ROLES", "Vai trò Quản trị đào tạo (admin) và vai trò được dùng chức năng đào tạo"],
        ["EDU_LEGACY_SYNC", "true: ghi song song iDAccountProject để AI-LMS cũ vẫn chạy trong thời gian chuyển tiếp"],
        ["EDU_ASSIGNMENT_DIR, EDU_EXAM_DIR, EDU_THESIS_DIR, EDU_INTERN_DIR", "Thư mục bài nộp, bài thi, hồ sơ (ngoài Kho Lớp)"],
        ["EDU_SUBMISSION_MAX_MB, _MAX_FILES, _EXTENSIONS", "Giới hạn tệp nộp (20 MB, 10 tệp, danh sách đuôi)"],
        ["EDU_GRADER_MODEL", "Mô hình chấm AI mặc định"],
        ["EDU_DEVOPS_SSH_KEY, EDU_DEVOPS_SCRIPT, EDU_DEVOPS_CODER_URL, EDU_DEVOPS_JUPYTER_URL", "DevOps Lab (mục 5.3)"],
        ["EDU_ARCHIVE_DIR, EDU_LMS_SITE", "Lưu trữ AI-LMS (mặc định ORGDIR/Edu/AI-LMS) và thư mục tệp AI-LMS"],
    ]),
    ("h2", "5.2. Nhập danh mục và người học"),
    ("p", "Mọi script trong scripts/edu/ mặc định chạy thử (chỉ báo cáo); thêm --apply để ghi. Script đọc cấu hình AI-LMS bằng "
          "bộ phân tích cú pháp, không chạy mã của AI-LMS."),
    ("code", ["cd /opt/ai-platform",
              "python scripts/edu/import_catalog.py --lms-dir <AI-LMS> --current-term 261 --apply",
              "python scripts/edu/provision_classes.py --term 261 --apply   # phân vùng, Kho, nhóm chat",
              "python scripts/edu/import_ldap.py --term 261 --apply         # SV, GV, giám sát từ iDAccountProject",
              "python scripts/edu/departments.py --suggest --units CNDL,CNPM > bo_mon.csv",
              "python scripts/edu/reconcile.py --term 261                   # đối chiếu LDAP / nhóm chat"]),
    ("h2", "5.3. DevOps Lab trên máy chủ Lab"),
    ("p", "AI Platform điều khiển DevOps qua SSH bằng khóa RIÊNG của mình (không dùng khóa của AI-LMS), chỉ chạy script "
          "devops.sh đã cài trên máy chủ Lab (build, status, remove, info). PassCode đi qua stdin, không nằm trong dòng lệnh, nhật "
          "ký hay API. Hướng dẫn cài: scripts/edu/devops/README.md; nhập danh sách máy chủ cũ: scripts/edu/import_devops.py."),
    ("code", ["# trên máy chủ AI Platform",
              "ssh-keygen -t ed25519 -N \"\" -C aiplatform-devops -f ~/.config/ithunder-devops/id_ed25519",
              "# trên máy chủ Lab: cài script, khóa SSH chỉ được chạy script",
              "sudo install -D -o root -g root -m 755 devops.sh /opt/ithunder/devops/devops.sh",
              "command=\"/opt/ithunder/devops/devops.sh --ssh\",no-pty,no-port-forwarding ssh-ed25519 AAAA… aiplatform-devops"]),
    ("h2", "5.4. Chạy song song với AI-LMS"),
    ("p", "Trong thời gian AI-LMS và AI OS cùng chạy, scripts/edu/parallel_sync.py mỗi lần chạy: (1) nhập thêm SV / GV mới ghi bên "
          "AI-LMS cho các học kỳ đang hoạt động (chỉ thêm, không gỡ ai), (2) đồng bộ tệp một chiều (mục 5.5), (3) đối chiếu sĩ "
          "số từng Lớp HP (SV chỉ có bên AI-LMS, chỉ có bên AI OS). Nên chạy hằng đêm bằng cron:"),
    ("code", ["15 2 * * *  cd /opt/ai-platform && /usr/local/venv/bin/python3 scripts/edu/parallel_sync.py --apply \\",
              "              --json /var/log/ithunder/edu_parallel_$(date +\\%F).json >> /var/log/ithunder/edu_parallel.log 2>&1"]),
    ("h2", "5.5. Di trú tệp"),
    ("p", "scripts/edu/migrate_files.py (cũng chạy trong parallel_sync.py) chép tệp AI-LMS (ORG_SITE) sang AI OS:"),
    ("t2", ["Tệp AI-LMS", "Chép tới"], [
        ["Classes/<Môn>/… (tài liệu giảng dạy)", "Kho Môn, thư mục AI-LMS (GV, SV của môn đọc)"],
        ["Classes/<Môn>/Sinh viên/…, Projects/…", "Lưu trữ AI-LMS (chỉ người quản lý môn) và, với --personal, Kho cá nhân của "
                                                  "từng SV: iDragonCloud/AI-LMS/<Môn>/"],
        ["Exams/, Intern/, Graduate/", "Lưu trữ AI-LMS (Tốt nghiệp: Quản trị đào tạo, Trưởng Bộ môn)"],
    ]),
    ("p", "Đồng bộ MỘT CHIỀU và chạy lại được: mỗi tệp đã chép được ghi sổ (iAIP_edu_migration_files) cùng cỡ và thời điểm sửa."),
    ("t2", ["Tình huống", "Kết quả"], [
        ["Tệp mới bên AI-LMS", "Chép (mới)"],
        ["Tệp đã đổi bên AI-LMS, bản AI OS chưa bị sửa", "Chép đè (đổi)"],
        ["Bản AI OS đã bị người dùng sửa", "Không đụng (xung đột)"],
        ["Bản AI OS đã bị xóa", "Không chép lại"],
        ["Đích đã có tệp do người dùng AI OS tạo", "Không đụng"],
    ]),
    ("note", "Cảnh báo", "Không bao giờ xóa tệp ở đích, không theo liên kết mềm. Chép vào Kho cá nhân (--personal --chown) chạy "
                         "trên máy chủ Kho bằng root: tiến trình hạ quyền về uidNumber của SV trước khi ghi, nên SV không thể dùng "
                         "liên kết mềm để ghi ra ngoài Kho của mình."),
    ("h2", "5.6. Lịch sử Tốt nghiệp và Thực tập"),
    ("p", "scripts/edu/import_graduation.py --history nhập Hội đồng, khung giờ giữa kỳ, Xưởng thực tập của mọi học kỳ đã kết thúc "
          "(chỉ đọc). Hồ sơ Tốt nghiệp của học kỳ cũ không nhập được tin cậy vì LDAP chỉ giữ bản ghi mới nhất; tệp gốc vẫn có "
          "trong Lưu trữ AI-LMS."),
    ("h2", "5.7. Ngày chuyển hẳn"),
    ("steps", ["Trong thời gian song song: parallel_sync.py --apply hằng đêm, xem báo cáo đối chiếu sĩ số.",
               "Một lần: import_graduation.py --history --apply.",
               "Ngày chuyển: khóa ghi AI-LMS; chạy parallel_sync.py --apply --personal lần cuối trên máy chủ Kho; kiểm tra báo cáo "
               "không còn xung đột, lỗi.",
               "Tắt AI-LMS; giữ thư mục tệp AI-LMS chỉ đọc một thời gian."]),
    ("h2", "5.8. Bảo mật"),
    ("ul", ["Không chép khóa bí mật của AI-LMS (khóa phiên Flask, khóa JWT, khóa SSH DevOps, chứng thư, mật khẩu trong .env) "
            "sang AI OS; khóa mới đặt ngoài kho mã nguồn.",
            "Bài nộp, bài thi, hồ sơ tốt nghiệp lưu ngoài Kho Lớp; Trợ lý AI của nhóm lớp không đọc được.",
            "Liên kết dạng ?sessionid=… của AI-LMS được thay bằng API có JWT, kiểm tra quyền theo lớp, môn, học kỳ.",
            "Tải tệp Lưu trữ AI-LMS và thao tác quản trị được ghi nhật ký định danh."]),
]


def set_widths(tbl, fracs):
    """Độ rộng cột theo tỉ lệ (tổng độ rộng giữ như bảng mẫu): tblGrid và tcW của mọi ô."""
    cols = tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))
    total = sum(int(c.get(qn("w:w"))) for c in cols)
    widths = [int(total * f) for f in fracs]
    for c, w in zip(cols, widths):
        c.set(qn("w:w"), str(w))
    for tr in tbl.findall(qn("w:tr")):
        for tc, w in zip(tr.findall(qn("w:tc")), widths):
            tcw = tc.find(qn("w:tcPr")).find(qn("w:tcW"))
            tcw.set(qn("w:w"), str(w))
            tcw.set(qn("w:type"), "dxa")


def build(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    blank = copy.deepcopy(blank_para(doc))
    H1, H2 = "1. Tổng quan", "1.1. iThunder AI OS là gì?"
    body_tpl = copy.deepcopy(doc.find("iThunder AI OS là nền tảng để một tổ chức", "p"))
    bullet_tpl = copy.deepcopy(doc.find("GATEWAY_NETWORK=internet: trang Đăng nhập", "p"))
    step_tpl = copy.deepcopy(doc.find("Người dùng nhập PassCode. Workspace gọi", "p"))
    code_tpl = copy.deepcopy(doc.find("cd ai-work", "tbl", nth=0))
    first_old = doc.heading(H1)
    end = doc.body.find(qn("w:sectPr"))
    anchor = end.getprevious()
    marker = anchor
    for block in CONTENT:
        kind = block[0]
        if kind in ("h1", "h2"):
            anchor = clone_heading(doc, H1 if kind == "h1" else H2, anchor, block[1])
        elif kind == "p":
            anchor = doc.clone_after(anchor, body_tpl, block[1])
        elif kind == "ul":
            for item in block[1]:
                anchor = doc.clone_after(anchor, bullet_tpl, item)
        elif kind == "steps":
            for n, s in enumerate(block[1], 1):
                anchor = doc.step_after(anchor, step_tpl, n, s)
        elif kind == "t2":
            el, t = clone_table(doc, "Bạn cầnĐọc", anchor, 2)
            for c, h in enumerate(block[1]):
                doc.set_cell(t, 0, c, h, note="-")
            for c, v in enumerate(block[2][0]):
                doc.set_cell(t, 1, c, v, note="-")
            for row in block[2][1:]:
                doc.add_row(t, row, note="-")
            set_widths(el, [0.32, 0.68])
            anchor = copy.deepcopy(blank)
            el.addnext(anchor)
        elif kind == "note":
            anchor = note_plain(doc, anchor, block[1], block[2], blank)
        elif kind == "shot":
            anchor = insert_picture(doc, anchor, os.path.join(SHOTS, block[1]), block[2], 16, "Ảnh màn hình 2. Quản trị Định danh")
        elif kind == "code":
            el = copy.deepcopy(code_tpl)
            anchor.addnext(el)
            doc.set_code(Table(el, doc.d), block[1])
            anchor = copy.deepcopy(blank)
            el.addnext(anchor)
    # bỏ nội dung TL2: từ chương 1 cũ tới hết phần cũ; và phần "Đọc trước" sau bảng nhãn (trừ hộp Lưu ý đầu)
    els = doc.elements()
    for e in els[els.index(first_old):els.index(marker) + 1]:
        doc.body.remove(e)
    read = doc.heading("Đọc trước khi bắt đầu")
    intro = read.getnext()
    doc.set_para(intro, "Tài liệu dành cho sinh viên, giảng viên, người quản lý đào tạo và kỹ sư vận hành Bản Giáo dục của "
                        "iThunder AI OS. Chương 2 dành cho sinh viên, chương 3 cho giảng viên, chương 4 cho người giám sát môn, "
                        "Trưởng Bộ môn, Quản trị đào tạo; chương 5 cho kỹ sư cài đặt và chuyển đổi từ AI-LMS. Đăng nhập, FaceID, "
                        "Kho Dữ liệu, Trao đổi trực tuyến xem TL1; cài đặt AI Platform xem TL2.")
    label_tbl = doc.find("NhãnÝ nghĩa", "tbl")
    e = label_tbl.getnext()
    stop = doc.heading("1. Tổng quan Bản Giáo dục")
    lưu_ý = None
    while e is not None and e is not stop:
        nxt = e.getnext()
        if lưu_ý is None and e.tag == qn("w:tbl") and doc.text_of(e).startswith("Lưu ý."):
            lưu_ý = e
            doc.set_note(e, "Mọi chức năng trong tài liệu này đang ở nhãn " + DEV + ": đã có trong mã nguồn nhánh edu-edition, "
                            "đã kiểm thử tự động và thử trên trình duyệt với dữ liệu mẫu, chưa triển khai cho người dùng.")
        elif e.tag == qn("w:p") and doc.text_of(e) == "" and e.getprevious() is lưu_ý:
            pass
        else:
            doc.body.remove(e)
        e = nxt
    # trang bìa, bảng thông tin, chân trang
    doc.set_para(doc.find("Hướng dẫn Cài đặt và Vận hành AI Platform", "p"), "Hướng dẫn Bản Giáo dục")
    doc.set_para(doc.find("Kiến trúc, quản trị hệ thống và tích hợp", "p"),
                 "Lớp Học phần, bài tập và chấm AI, thi, tốt nghiệp, thực tập, DevOps Lab và chuyển đổi từ AI-LMS")
    t = doc.d.tables[0]
    rows = {
        "Phiên bản tài liệu": f"0.1, bản dự thảo ngày {DATE}",
        "Phiên bản phần mềm": "AI Platform và AI Workspace nhánh edu-edition ngày 06/12/2026 (iThunder-AI-OS PR #13, ai-workspace "
                              "PR #27), Bản Giáo dục EDITION=edu; chưa triển khai",
        "Dành cho": "Sinh viên, giảng viên, người quản lý đào tạo, kỹ sư vận hành Bản Giáo dục",
        "Trạng thái": "Dự thảo để góp ý. Ảnh màn hình dùng dữ liệu mẫu, không có dữ liệu thật của người học.",
    }
    for needle, v in rows.items():
        doc.set_cell(t, doc.find_row(t, needle), 1, v)
    for r in list(t.rows):
        if r.cells[0].text.startswith("Khung kiến trúc"):
            t._tbl.remove(r._tr)
    for s in doc.d.sections:
        for part in (s.footer, s.first_page_footer):
            for p in part.paragraphs:
                for tnode in p._p.iter(qn("w:t")):
                    if tnode.text and "Cài đặt và Vận hành AI Platform" in tnode.text:
                        tnode.text = tnode.text.replace("Cài đặt và Vận hành AI Platform", "Hướng dẫn Bản Giáo dục")
    doc.d.core_properties.title = "Hướng dẫn Bản Giáo dục"
    doc.d.core_properties.subject = "iThunder AI OS – TL3"
    renumber_shots(doc)
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = build(src, os.path.join(out, T3 + ".src.docx"))
    print("tl3", len(d.changes), "thay đổi")
