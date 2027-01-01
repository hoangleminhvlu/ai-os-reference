# ai-os-reference

Tài liệu tham chiếu công khai của iThunder AI OS. Kho này chỉ theo dõi thư mục `aios-docs/`; các tài liệu khác trong thư mục làm việc (Tờ trình, TARA, NISCI, Tech, PDF giới thiệu, thư mục nội bộ `noi-bo/`) không đưa lên kho.

## aios-docs

| Tệp | Nội dung |
|---|---|
| `iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.{docx,pdf}` | **TL1 – Hướng dẫn sử dụng AI Workspace**, bản 0.50 (01/01/2027). Dành cho người dùng cuối: đăng nhập và FaceID, cài ứng dụng, AI Chat/Work, Kho Dữ liệu, Trao đổi trực tuyến, Hồ sơ cá nhân, xử lý lỗi; Phụ lục B, C cho Trưởng nhóm, Quản trị viên. Mới nhất: Xác thực FaceID bằng Liveness theo người dùng, nay là ĐÃ CÓ tại AI-TECH, TOBOIT, VLU-CNTT (2.5, 9.1, Phụ lục C) |
| `iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.{docx,pdf}` | **TL2 – Cài đặt và Vận hành AI Platform**, bản 0.45 (01/01/2027). Dành cho kỹ sư, đội vận hành, nhà cung cấp phần mềm: kiến trúc, cài đặt, định danh, Kho, mô hình, nâng cấp, kiểm thử, xử lý sự cố, API, tích hợp (Phụ lục E). Mới nhất: Xác thực FaceID bằng Liveness theo người dùng, nay là ĐÃ CÓ; kết quả triển khai ngày 01/01/2027 (8.3, 9.4, Phụ lục A, B) |
| `iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.{docx,pdf}` | **TL3 – Hướng dẫn Bản Giáo dục** (EDITION=edu), bản 0.24 (01/01/2027). Dành cho giảng viên, sinh viên, quản trị đào tạo: Lớp Học phần, đăng ký học phần, bài tập và chấm AI, thi, tốt nghiệp, DevOps Lab, Trợ lý AI lập trình; cài đặt và chuyển đổi từ AI-LMS |
| `screenshots/` | Ảnh màn hình dùng trong TL1, TL2, TL3 (dữ liệu mẫu, AI Gateway giả lập) |
| `screenshots/_tools/` | Công cụ chụp ảnh và dựng tài liệu (xem bên dưới) |
| `nginx_de_xuat/` | Đề xuất thay đổi cấu hình nginx cho AI Gateway (`<IP_AI_GATEWAY>` thay bằng IP nội bộ thật khi áp dụng) |
| `mau_tich_hop/` | Mã mẫu MCP Server cho nhà cung cấp phần mềm (Phụ lục E của TL2) |

Lịch sử từng phiên bản nằm trong chính tài liệu, ở các mục "Những điểm mới trong bản ...". Ba nhãn trạng thái: **ĐÃ CÓ**, **ĐANG PHÁT TRIỂN**, **ĐỊNH HƯỚNG**.

## Công cụ trong `screenshots/_tools/`

- **Chụp ảnh, dữ liệu mẫu:** `mock_docs.py` (AI Gateway giả lập, cổng 8098), `vite.docs.config.mjs` (Vite cổng 5175, chạy từ thư mục AI Workspace, đổi bằng `DOCS_WORKSPACE`), `shots.mjs` (Playwright). Ảnh ứng dụng Windows, Android chụp với `MOCK_NETWORK=onpremise`.
- **Ảnh Liveness:** `mock_liveness.py` (chạy thay `mock_docs.py`, cùng cổng), `shots_liveness.cjs <thư mục ra>`, `compose_liveness.py` (cắt, ghép); ảnh `tl1_26` đến `tl1_28` và `tl2_08`, khuôn mặt là hình vẽ.
- **Bản Giáo dục:** `mock_edu.py` (router /api/edu, /api/agent thật; Tổ chức tạm DOCS-EDU trong PostgreSQL cục bộ, dừng bằng Ctrl+C để tự dọn; đổi thư mục AI Platform bằng `DOCS_AIP`), `shots_edu.cjs`, `build_tl3.py`.
- **Sửa DOCX:** `docedit.py`, `doc_versioning.py` (thêm mục "Những điểm mới", chèn ảnh, đánh lại số, đổi nhãn). Mỗi bản có một script `update_*.py` dựng từ bản liền trước: `update_tl1_v0xx.py` (TL1), `update_v0xx.py` (TL2), `update_tl3_v0xx.py` (TL3); từ 22/12/2026 đặt tên theo nội dung và ngày, ví dụ `update_liveness_20261228.py`.
- **Mục lục và PDF:** `build_toc.py`.

Đường dẫn thư mục tạm trong một số script cần sửa lại trước khi chạy.

## Mục lục

Mục lục trong DOCX là trường Word đã điền sẵn kết quả (bookmark, liên kết, PAGEREF) bằng `screenshots/_tools/build_toc.py` (tham số `TL1`, `TL2` hoặc `TL3` để dựng một tài liệu; đầu vào là bản chưa điền mục lục đặt ở `_tools/toc_work/<tên>.src.docx`), số trang lấy từ PDF do LibreOffice xuất. Nếu sửa tài liệu trong Word, bấm Update Field rồi lưu lại PDF.

Kho này là công khai: không đưa vào khóa, mật khẩu, địa chỉ IP nội bộ, dữ liệu người dùng thật, cũng như phụ lục và bản lưu trữ dành cho nội bộ.
