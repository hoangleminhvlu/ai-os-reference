# -*- coding: utf-8 -*-
"""TL1 bản 0.40 (16/12/2026): một ứng dụng AI Workspace cho mọi AI Platform (AI Workspace 6.12.16: ai-workspace PR #46 + #47,
main 262fd56, Release v6.12.16; ứng dụng iThunder AI Workspace EDU dừng phát triển, kho ai-workspace-edu và
ai-workspace-edu-releases chỉ đọc; AI Platform Bản Giáo dục trả edition, features ở /api/org/info: iThunder-AI-OS-EDU PR #4,
main d85f7b9, chưa triển khai).
- Trang bìa; "Những điểm mới trong bản 0.40"; 2.4 (đoạn nhãn bản); 2.8 (đoạn mới Một ứng dụng cho mọi AI Platform, bản mới
  nhất, tên tệp 6.12.16); 3.1 (dòng CHỨC NĂNG); 3.4; 12.1; Phụ lục C (đoạn mới Chức năng theo AI Platform).
Không thêm ảnh màn hình.
Đầu vào: TL1 bản 0.39 ĐÃ điền mục lục. Đầu ra: bản 0.40 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chạy
build_toc.py TL1 (đọc _tools/toc_work/<tên>.src.docx).
    python update_tl1_v040.py <TL1_v039.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import new_section, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE = "16/12/2026"
DEV = "[[ĐANG PHÁT TRIỂN]]"
OK = "[[ĐÃ CÓ]]"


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


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.40, bản dự thảo ngày {DATE} (cập nhật bản 0.39: một ứng dụng AI Workspace cho mọi AI Platform)")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1, "AI Workspace nhánh main ngày 15/12/2026;",
                 f"AI Workspace nhánh main ngày {DATE};")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1,
                 "ứng dụng iThunder AI Workspace EDU 6.12.15 cho Bản Giáo dục (xem TL3)",
                 f"ứng dụng 6.12.16 (một ứng dụng cho mọi AI Platform) phát hành ngày {DATE}, thay cho ứng dụng iThunder AI "
                 "Workspace EDU 6.12.13 đến 6.12.15 (dừng phát triển); nhận biết bản, chức năng của AI Platform cần AI Platform "
                 f"Bản Giáo dục nhánh main ngày {DATE} (chưa triển khai)")

    new_section(doc, "Những điểm mới trong bản 0.39", "Những điểm mới trong bản 0.40",
                f"So với bản 0.39, AI Workspace có một ứng dụng cho mọi AI Platform {OK}: ứng dụng 6.12.16 (phát hành ngày "
                f"{DATE}) dùng cho bản Doanh nghiệp, Bản Giáo dục và các bản theo lĩnh vực sau này, thay cho ứng dụng "
                "iThunder AI Workspace EDU riêng:",
                "So với bản 0.38, phần thiết bị tin cậy trên điện thoại có ảnh màn hình",
                "Tên hộp thoại là Xác nhận PassCode",
                [("Một ứng dụng cho mọi AI Platform; ứng dụng iThunder AI Workspace EDU dừng phát triển", "2.8"),
                 ("Ứng dụng tự nhận biết bản, chức năng của AI Platform; nhãn Bản Giáo dục, Bản Doanh nghiệp trên màn hình "
                  "đăng nhập", "2.4, 2.8, Phụ lục C"),
                 ("Mục Trợ lý AI lập trình ở thanh bên trái khi AI Platform có và đã bật", "3.1, 3.4, 12.1"),
                 ("Tên tệp tải về theo bản 6.12.16", "2.8")])

    # ---- 2.4: nhãn bản trên khung AI Workspace của Tổ chức
    p = para_with(doc, "Ô nhập che ký tự; bấm biểu tượng con mắt để xem khi gõ.")
    doc.para_after(p, p, f"Từ 6.12.16, khung **AI Workspace của Tổ chức** có thêm nhãn **Bản Giáo dục** hoặc **Bản Doanh "
                         f"nghiệp** {DEV} khi AI Platform của Tổ chức cho biết bản đang chạy (cần AI Platform cập nhật; AI "
                         "Platform 6.12.x không có nhãn). Ứng dụng dùng thông tin này để chỉ hiện những mục AI Platform có "
                         "(mục 2.8).")

    # ---- 2.8: bản mới nhất, đoạn Một ứng dụng cho mọi AI Platform, tên tệp
    p = para_with(doc, "Ngoài trình duyệt web, bạn có thể dùng AI Workspace như một ứng dụng")
    doc.replace_in(p, "Bản 6.12.9 cho Windows và Android tải được từ trang phát hành",
                   "Bản mới nhất 6.12.16 cho Windows, Linux và Android tải được từ trang phát hành")
    doc.para_after(p, p,
                   f"**Một ứng dụng cho mọi AI Platform** {OK}. Từ bản 6.12.16 (ngày {DATE}), ứng dụng iThunder AI Workspace "
                   "dùng cho mọi Tổ chức và mọi bản AI Platform: bản Doanh nghiệp 6.12.x, Bản Giáo dục và các bản dành riêng "
                   "cho từng lĩnh vực sau này. Ứng dụng riêng iThunder AI Workspace EDU (6.12.13 đến 6.12.15) dừng phát triển: "
                   "người đang dùng hãy cài ứng dụng 6.12.16 rồi gỡ bản EDU (hai ứng dụng khác mã định danh nên không tự cài "
                   "đè), rồi nhập lại địa chỉ AI Gateway của Tổ chức. Sau khi kết nối AI Gateway, ứng dụng đọc bản và các chức "
                   "năng AI Platform của Tổ chức đang bật để chỉ hiện những mục dùng được, như Lớp Học phần, Trợ lý AI lập "
                   "trình; AI Platform chưa cập nhật thì ứng dụng tự dò từng chức năng, mục nào AI Platform không có thì ẩn. "
                   "Khi Tổ chức thêm chức năng mới trên AI Platform, ứng dụng cũ vẫn dùng được (chỉ không có mục mới); cài bản "
                   "mới để dùng thêm khi Tổ chức cho phép.")
    n = 0
    for el in doc.body.iter(qn("w:t")):
        if el.text and "iThunder-AI-Workspace-6.12.15-" in el.text:
            el.text = el.text.replace("iThunder-AI-Workspace-6.12.15-", "iThunder-AI-Workspace-6.12.16-")
            n += 1
    assert n >= 6, n
    doc.changes.append(f"2.8: tên tệp 6.12.15 -> 6.12.16 ({n} chỗ)")

    # ---- 3.1: dòng CHỨC NĂNG của thanh bên trái
    t = doc.table("Trao đổi trực tuyến (không có với Khách), Lịch sử Làm việc")
    r = doc.find_row(t, "Trao đổi trực tuyến (không có với Khách), Lịch sử Làm việc")
    doc.replace_in(t.rows[r]._tr, ". Trang Kho Tri thức và Tích hợp MCP mở bằng lệnh nhanh",
                   ". Khi AI Platform có và đã bật: Lớp Học phần (TL3), Trợ lý AI lập trình (từ 6.12.16, chỉ trên máy tính; "
                   "TL3, chương 6). Trang Kho Tri thức và Tích hợp MCP mở bằng lệnh nhanh")

    # ---- 3.4: trang quản trị trên điện thoại
    p = para_with(doc, "Trang quản trị: Quản trị Định danh, Quản trị Phân vùng Kho Tri thức")
    doc.replace_in(p, "ứng dụng EDU: thêm Trợ lý AI lập trình", "Trợ lý AI lập trình (khi AI Platform có)")

    # ---- 12.1
    t = doc.table("Tôi không nhận được PassCode?")
    r = doc.find_row(t, "Điện thoại không còn hỏi quét khuôn mặt?")
    r = doc.add_row(t, ["Không thấy mục Trợ lý AI lập trình hoặc Lớp Học phần?",
                        "Các mục này chỉ hiện khi AI Platform của Tổ chức có chức năng và đã bật (Lớp Học phần: Bản Giáo dục; "
                        "Trợ lý AI lập trình: Bản Giáo dục, từ ứng dụng 6.12.16, chỉ trên máy tính). Hỏi Quản trị viên của Tổ "
                        "chức (mục 2.8)."], like=r, after=r)
    doc.add_row(t, ["Đang dùng ứng dụng iThunder AI Workspace EDU?",
                    "Từ 6.12.16 chỉ còn một ứng dụng: cài iThunder AI Workspace 6.12.16, nhập lại địa chỉ AI Gateway của Tổ "
                    "chức, rồi gỡ bản EDU (mục 2.8)."], like=r, after=r)

    # ---- Phụ lục C
    p = para_with(doc, "Khi AI Platform đã cập nhật, điện thoại quét FaceID thành công được tin cậy 30 ngày")
    doc.para_after(p, p, f"**Chức năng theo AI Platform** {DEV}. Từ ứng dụng 6.12.16, AI Workspace đọc bản (edition) và các "
                         "chức năng đang bật (features: Giáo dục, Trợ lý AI lập trình, Trao đổi trực tuyến, MCP Server) ở địa "
                         "chỉ công khai /api/org/info của AI Platform để ẩn, hiện từng mục; đây chỉ là giao diện, AI Platform vẫn "
                         "kiểm tra quyền ở từng yêu cầu. AI Platform Bản Giáo dục trả thông tin này từ nhánh main ngày "
                         f"{DATE} (chưa triển khai); AI Platform 6.12.x không trả, ứng dụng tự dò từng chức năng. Bật Trợ lý AI "
                         "lập trình bằng biến AGENT_API_ENABLED (TL3, mục 6.4).")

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
