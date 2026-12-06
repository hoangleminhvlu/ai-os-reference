# -*- coding: utf-8 -*-
"""TL2 bản 0.28 (06/12/2026): AI-TECH Center đã triển khai AI Platform (iThunder-AI-OS main 4b9af6e) và bản Web
(ai-workspace main 265d81d) ngày 06/12/2026: chế độ Tự động (8.10) chuyển nhãn sang ĐÃ CÓ. Bộ phát hành ứng dụng 6.12.6
có lựa chọn Tự động (ai-workspace PR #29). Ứng dụng Windows, Android giữ ĐANG PHÁT TRIỂN.
Đầu vào: TL2 bản 0.27 ĐÃ điền mục lục. Đầu ra: bản 0.28 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v028.py <TL2_v027.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import flip_label, new_section, unfill_toc  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
DATE, VER, OLD = "06/12/2026", "6.12.6", "6.11.30"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def para(doc, needle):
    hits = [p for p in doc.body.iter(f"{{{W}}}p") if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.28, bản dự thảo ngày {DATE} (cập nhật bản 0.27: chế độ Tự động đã triển khai tại AI-TECH Center, "
                 f"bộ phát hành ứng dụng {VER})")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 f"AI Workspace {VER} và AI Platform 6.11.18 (nhánh main ngày {DATE}, sau khi hợp nhất PR #5 đến #12 và #14 "
                 "của iThunder-AI-OS, PR #6 đến #24, #28 và #29 của ai-workspace; AI-TECH Center đã triển khai AI Platform "
                 f"4b9af6e và bản Web 265d81d ngày {DATE})")
    new_section(doc, "Những điểm mới trong bản 0.27", "Những điểm mới trong bản 0.28",
                "AI-TECH Center đã triển khai AI Platform (iThunder-AI-OS main 4b9af6e) và bản Web (ai-workspace main 265d81d) "
                f"ngày {DATE} theo thứ tự ở mục 9.4. Chế độ Tự động chuyển nhãn sang [[ĐÃ CÓ]]; ứng dụng máy trạm vẫn là bản "
                "thử nghiệm:",
                "Bổ sung AI Gateway tự chọn mô hình LLM",
                "Chế độ Tự động: phân loại câu hỏi, On-Premise trước",
                [("Chế độ Tự động đã chạy tại AI-TECH Center: phân loại câu hỏi, On-Premise trước, On-Clouds khi được quyền "
                  "và có khuyến cáo", "8.10, 5.5, 9.4"),
                 (f"Bộ phát hành ứng dụng {VER}, có lựa chọn Tự động (ai-workspace PR #29)", "4.6, 11.3")])

    for needle in ["(iThunder-AI-OS PR #14, ai-workspace PR #28). Người dùng chọn Tự",
                   "(mục 8.10) chọn On-Premise hay On-Clouds"]:
        flip_label(doc, needle)

    # ---- 4.6 bộ phát hành 6.12.6
    p = para(doc, f"Bản thử nghiệm {OLD} cho Windows và Android")
    doc.replace_in(p, f"Bản thử nghiệm {OLD}", f"Bản thử nghiệm {VER}")
    p = para(doc, "Phiên bản lấy theo package.json")
    doc.replace_in(p, f"({OLD}, theo quy ước 6.tháng.ngày)",
                   f"({VER}, theo quy ước 6.tháng.ngày, không viết số 0 đứng đầu vì semver)")
    doc.replace_in(p, "(61130)", "(61206)")
    p = para(doc, "GitHub Releases: bản")
    doc.replace_in(p, f"bản {OLD} được đăng", f"bản {VER} được đăng")
    doc.replace_in(p, f"thẻ v{OLD}", f"thẻ v{VER}")
    p = para(doc, f"Cài bộ cài Windows hoặc APK {OLD}")
    doc.replace_in(p, OLD, VER)
    p = para(doc, "Mã nguồn ai-platform (AI Platform 6.11.18), ai-work")
    doc.replace_in(p, f"ứng dụng {OLD})", f"ứng dụng {VER})")
    doc.replace_in(p, f"AI Workspace {OLD} (PR #24)", f"AI Workspace {OLD} (PR #24), AI Workspace {VER} (PR #29)")

    # ---- 9.4 kết quả triển khai, 11.3 ứng dụng cũ
    p = para(doc, "Nâng cấp lên bản ngày 06/12/2026 (chế độ Tự động)")
    doc.replace_in(p, "bản Web cũ vẫn chạy, chỉ chưa có mục Tự động.",
                   f"bản Web cũ vẫn chạy, chỉ chưa có mục Tự động. AI-TECH Center đã nâng cấp theo đúng thứ tự này ngày "
                   f"{DATE}. Ứng dụng Windows, Android cần bản {VER} trở lên mới có mục Tự động.")
    p = para(doc, "AI Platform chưa có iThunder-AI-OS PR #14, bản Web chưa có ai-workspace PR #28")
    doc.replace_in(p, "hoặc MODEL_ROUTER_ENABLED=false",
                   f"ứng dụng Windows, Android cũ hơn {VER}, hoặc MODEL_ROUTER_ENABLED=false")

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
