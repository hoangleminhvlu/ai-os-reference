# -*- coding: utf-8 -*-
"""TL2 bản 0.26 (01/12/2026): AI-TECH Center đã triển khai AI Platform (iThunder-AI-OS main 48e5f46) và bản Web
(ai-workspace main d582a30, 6.11.30) ngày 30/11/2026, đã chạy script sửa giờ; các chức năng mới chuyển nhãn sang ĐÃ CÓ.
Bộ phát hành ứng dụng 6.11.30 (ai-workspace PR #24). Ứng dụng Windows, Android, Cỡ chữ (chỉ ứng dụng) giữ ĐANG PHÁT TRIỂN.
Đầu vào: TL2 bản 0.25 ĐÃ điền mục lục. Đầu ra: bản 0.26 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v026.py <TL2_v025.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import flip_label, new_section, unfill_toc  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
DATE, VER, OLD = "01/12/2026", "6.11.30", "6.11.29"


def para(doc, needle):
    hits = [p for p in doc.body.iter(f"{{{W}}}p") if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.26, bản dự thảo ngày {DATE} (cập nhật bản 0.25: triển khai tại AI-TECH Center ngày 30/11/2026, "
                 f"bộ phát hành ứng dụng {VER})")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 f"AI Workspace {VER} và AI Platform 6.11.18 (nhánh main ngày 30/11/2026, sau khi hợp nhất PR #5 đến #12 của "
                 "iThunder-AI-OS và PR #6 đến #24 của ai-workspace; đã triển khai tại AI-TECH Center ngày 30/11/2026)")
    new_section(doc, "Những điểm mới trong bản 0.25", "Những điểm mới trong bản 0.26",
                "AI-TECH Center đã triển khai AI Platform (iThunder-AI-OS main 48e5f46) và bản Web (ai-workspace main d582a30) "
                "ngày 30/11/2026, và đã chạy script sửa giờ câu hỏi cũ. Các chức năng sau chuyển nhãn sang [[ĐÃ CÓ]]; ứng dụng "
                "máy trạm vẫn là bản thử nghiệm:",
                "Bổ sung sửa lỗi thứ tự Lịch sử Làm việc",
                "Lịch sử Làm việc sắp theo thứ tự ghi",
                [("Mô hình On-Clouds theo vai trò; mô hình của Trợ lý AI theo hội thoại", "5.6, 8.6"),
                 ("Kết thúc nhóm, Xuất DOCX, Lưu trữ nhóm; khung mã nguồn", "8.6, 8.8"),
                 ("Thứ tự nâng cấp: AI Platform, script sửa giờ, rồi bản Web giữ config.js riêng của Tổ chức", "9.4"),
                 (f"Bộ phát hành ứng dụng {VER} (ai-workspace PR #24)", "4.6")])

    for needle in ["chỉ các vai trò trong AI_ONCLOUDS_ROLES", "lưu theo hội thoại (metadata.model", "(iThunder-AI-OS PR #12, ai-workspace PR #22). Người quản lý",
                   "Giao diện hiển thị khối mã trong câu trả lời bằng khung mã nguồn"]:
        flip_label(doc, needle)

    # ---- 4.6 bộ phát hành 6.11.30
    p = para(doc, f"Bản thử nghiệm {OLD} cho Windows và Android")
    doc.replace_in(p, f"Bản thử nghiệm {OLD}", f"Bản thử nghiệm {VER}")
    p = para(doc, "Phiên bản lấy theo package.json")
    doc.replace_in(p, f"({OLD},", f"({VER},")
    doc.replace_in(p, "(61129)", "(61130)")
    p = para(doc, "GitHub Releases: bản")
    doc.replace_in(p, f"bản {OLD} được đăng", f"bản {VER} được đăng")
    doc.replace_in(p, f"thẻ v{OLD}", f"thẻ v{VER}")
    p = para(doc, f"Cài bộ cài Windows hoặc APK {OLD}")
    doc.replace_in(p, OLD, VER)
    p = para(doc, "Mã nguồn ai-platform (AI Platform 6.11.18), ai-work")
    doc.replace_in(p, f"ứng dụng {OLD})", f"ứng dụng {VER})")
    doc.replace_in(p, f"AI Workspace {OLD} (PR #21)", f"AI Workspace {OLD} (PR #21), AI Workspace {VER} (PR #24)")

    # ---- 9.4 lưu ý nâng cấp: kết quả triển khai tại AI-TECH Center
    p = para(doc, "Nâng cấp lên bản ngày 30/11/2026")
    doc.replace_in(p, "Triển khai AI Platform và bản Web cùng lúc.",
                   "Triển khai AI Platform trước, bản Web ngay sau đó; khi chép bản Web, giữ nguyên config.js của Tổ chức "
                   "(mô hình mặc định, danh sách mô hình riêng).")
    doc.replace_in(p, "Hướng dẫn: scripts/HUONG_DAN_SUA_GIO_LICH_SU.md.",
                   "Hướng dẫn: scripts/HUONG_DAN_SUA_GIO_LICH_SU.md. AI-TECH Center đã nâng cấp theo đúng thứ tự này ngày "
                   "30/11/2026 (API /api/comm/archive trả 401 khi chưa đăng nhập, tức đã có Lưu trữ nhóm).")

    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = tl2(src, os.path.join(out, T2[:-5] + ".src.docx"))
    print("tl2", len(d.changes), "thay đổi")
    for c in d.changes:
        if c != "-":
            print("  -", c)
