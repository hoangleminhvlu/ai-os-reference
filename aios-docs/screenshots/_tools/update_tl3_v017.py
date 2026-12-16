# -*- coding: utf-8 -*-
"""TL3 bản 0.17 (16/12/2026): một ứng dụng AI Workspace cho mọi AI Platform, thay ứng dụng iThunder AI Workspace EDU
(ai-workspace PR #46 + #47, main 262fd56, Release v6.12.16; kho ai-workspace-edu, ai-workspace-edu-releases chỉ đọc;
AI Platform Bản Giáo dục trả edition, features ở /api/org/info: iThunder-AI-OS-EDU PR #4, main d85f7b9, chưa triển khai).
- Trang bìa; hộp Lưu ý "Ý nghĩa nhãn"; hộp Lưu ý 1.1; 1.4 (đoạn ứng dụng); 5.1 (đoạn mới một AI Workspace, gói Web); 6.1.
Không thêm ảnh màn hình.
Đầu vào: TL3 bản 0.16 ĐÃ điền mục lục. Đầu ra: bản 0.17 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chạy
build_toc.py TL3.
    python update_tl3_v017.py <TL3_v016.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE = "16/12/2026"
DEV = "[[ĐANG PHÁT TRIỂN]]"
OK = "[[ĐÃ CÓ]]"
RELEASES = "https://github.com/hoangleminhvlu/ai-workspace/releases/latest"


def para_with(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.17, bản dự thảo ngày {DATE} (cập nhật bản 0.16: một ứng dụng AI Workspace cho mọi AI Platform, thay ứng "
                 "dụng EDU)")
    r = doc.find_row(t, "Phiên bản phần mềm đối chiếu")
    doc.replace_in(t.rows[r]._tr, "cần AI Platform Bản Giáo dục 4632629 (gói triển khai chưa chạy);",
                   "cần AI Platform Bản Giáo dục 4632629 (gói triển khai chưa chạy); ứng dụng 6.12.16 (một ứng dụng cho mọi AI "
                   f"Platform, ai-workspace 262fd56) phát hành ngày {DATE}, thay cho ứng dụng iThunder AI Workspace EDU (dừng "
                   "phát triển); AI Platform Bản Giáo dục d85f7b9 trả bản, chức năng cho AI Workspace (chưa triển khai);")

    # ---- hộp Lưu ý "Ý nghĩa nhãn"
    box = doc.find("Lưu ý. Từ ngày 07/12/2026, Bản Giáo dục chạy dùng thử", "tbl")
    doc.replace_in(box, "Từ ngày 13/12/2026, Bản Giáo dục có kho mã nguồn và ứng dụng AI Workspace EDU riêng, tách từ bản "
                        "6.12.11 (mục 5.1);",
                   "Từ ngày 13/12/2026, AI Platform Bản Giáo dục có kho mã nguồn riêng, tách từ bản 6.12.11; từ ngày "
                   f"{DATE}, lại chỉ còn một ứng dụng AI Workspace cho mọi AI Platform (mục 1.4, 5.1);")

    # ---- hộp Lưu ý 1.1: viết lại (thay câu ứng dụng EDU)
    box = doc.find("Lưu ý. Bản Giáo dục đã triển khai dùng thử tại AI Gateway", "tbl")
    doc.set_note(box,
                 "Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin (VLU-CNTT, "
                 "https://ai-tech.vlu.edu.vn) ngày 07/12/2026, có dữ liệu đào tạo thật: danh mục từ AI-LMS và Lớp HP, người học "
                 "của Học kỳ 252 (mục 5.2). Đăng ký học phần Học kỳ 252 (mục 2.2) mở từ 17:02 ngày 07/12/2026 đến 23:59 ngày "
                 "20/12/2026. Các Tổ chức khác, kể cả AI-TECH Center, chạy Bản Doanh nghiệp. Dùng ứng dụng Windows, Android, "
                 f"Linux hiện hành (trang phát hành {RELEASES}): lần đầu mở, nhập địa chỉ AI Gateway của Khoa "
                 "(https://ai-tech.vlu.edu.vn) rồi đăng nhập; mục Lớp Học phần có ngay trong ứng dụng. Từ 6.12.16 (ngày "
                 f"{DATE}), **một ứng dụng cho mọi AI Platform** có cả Trợ lý AI lập trình (chương 6), thay cho ứng dụng riêng "
                 "**iThunder AI Workspace EDU** (6.12.13 đến 6.12.15, dừng phát triển): người đang dùng bản EDU hãy cài ứng "
                 "dụng 6.12.16 rồi gỡ bản EDU (mục 1.4). Từ ngày 09/12/2026, bản Web của các Tổ chức đóng lại; Khoa CNTT vẫn mở "
                 "bản Web trong thời gian đăng ký học phần (tới 20/12/2026), sau đó dùng ứng dụng như các Tổ chức khác. Ứng "
                 "dụng cho iPhone, iPad, máy Mac đang được build thử, chưa phát hành (TL1, mục 2.8): sau khi bản Web đóng, "
                 "người chỉ có các thiết bị này dùng máy Windows, máy Linux (ứng dụng Linux bản thử nghiệm, TL1 mục 2.8) hoặc "
                 "điện thoại Android (ví dụ máy của phòng thực hành), hoặc liên hệ Khoa.",
                 note="Hộp Lưu ý 1.1: một ứng dụng cho mọi AI Platform thay ứng dụng EDU")

    # ---- 1.4
    p = para_with(doc, "Mục Lớp Học phần có trên ứng dụng Windows, Android từ bản 6.12.8")
    doc.replace_in(p, "(bản hiện hành 6.12.9)", "(bản hiện hành 6.12.16)")
    doc.replace_in(p, "Ứng dụng iThunder AI Workspace EDU (Windows, Android, Linux; bản đầu tiên 6.12.13 ngày 13/12/2026, bản "
                      "mới nhất 6.12.15 ngày 15/12/2026) cũng có mục này.",
                   f"Từ 6.12.16 (ngày {DATE}), một ứng dụng dùng cho mọi AI Platform, thay cho ứng dụng iThunder AI Workspace "
                   "EDU (6.12.13 đến 6.12.15, dừng phát triển); khi AI Platform cho biết, màn hình đăng nhập có nhãn Bản Giáo "
                   "dục (TL1, mục 2.4, 2.8).")

    # ---- 5.1: một AI Workspace cho mọi AI Platform; gói Web
    p = para_with(doc, "Ngày 13/12/2026, bản 6.12.11 đóng băng")
    doc.para_after(p, p, f"{OK} Ngày {DATE}, chỉ còn một AI Workspace cho mọi AI Platform: kho ai-workspace (ứng dụng "
                         "vn.aitech.aiworkspace) nhận toàn bộ chức năng của AI Workspace Bản Giáo dục, gồm Trợ lý AI lập "
                         "trình, và phát hành ứng dụng 6.12.16 cho Windows, Android, Linux; kho ai-workspace-edu và "
                         "ai-workspace-edu-releases chuyển sang chỉ đọc (bản phát hành cũ vẫn tải được). AI Workspace đọc bản "
                         "(edition) và chức năng (features) ở /api/org/info để hiện mục Lớp Học phần, Trợ lý AI lập trình "
                         f"{DEV}: AI Platform Bản Giáo dục trả thông tin này từ d85f7b9 (chưa triển khai); AI Platform chưa trả "
                         "thì ứng dụng dò /api/edu/info, /api/agent/config. AI Platform Bản Giáo dục vẫn là kho riêng "
                         "(iThunder-AI-OS-EDU); Bản Doanh nghiệp 6.12.x chỉ nhận sửa lỗi.")
    p = para_with(doc, "Gói triển khai Bản Giáo dục (13/12/2026")
    doc.replace_in(p, "Khi bản Web đóng (mặc định), trang giới thiệu dẫn người dùng tới ứng dụng iThunder AI Workspace EDU.",
                   "Khi bản Web đóng (mặc định), trang giới thiệu của gói Web ngày 13/12/2026 dẫn tới ứng dụng iThunder AI "
                   "Workspace EDU; gói Web dựng từ ai-workspace (từ 6.12.16) dẫn tới ứng dụng chung.")

    # ---- 6.1: Khi nào thấy
    p = para_with(doc, "Khi nào thấy: Tổ chức đã cập nhật AI Platform Bản Giáo dục")
    doc.set_para(p, "**Khi nào thấy**: Tổ chức đã cập nhật AI Platform Bản Giáo dục và bật chức năng (chưa Tổ chức nào bật). "
                    "Trên bản Web hoặc ứng dụng máy tính từ 6.12.16, bấm mục **Trợ lý AI lập trình** ở thanh bên trái (chỉ "
                    "hiện khi AI Platform có và đã bật chức năng) hoặc gõ lệnh **/agents** trong khung Chat. Trang báo Tổ chức "
                    "chưa bật, hoặc vai trò chưa được tạo khóa, nếu chưa đủ điều kiện. Ứng dụng 6.12.15 trở về trước không có "
                    "trang này (trừ ứng dụng EDU đã dừng phát triển); với AI Platform không có chức năng này (như 6.12.x), mục "
                    "và lệnh /agents được ẩn, mở thẳng trang chỉ thấy lời báo chưa có chức năng. Trên điện thoại (giao diện "
                    "gọn), trang chỉ nhắc dùng máy tính hoặc máy tính bảng.",
                 note="6.1: mở Trợ lý AI lập trình từ thanh bên trái, ứng dụng 6.12.16")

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
