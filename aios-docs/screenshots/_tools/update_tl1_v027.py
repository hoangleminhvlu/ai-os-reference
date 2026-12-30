# -*- coding: utf-8 -*-
"""TL1 bản 0.27 (06/12/2026): AI-TECH Center đã triển khai chế độ Tự động ngày 06/12/2026 (AI Platform iThunder-AI-OS
main 4b9af6e, Web ai-workspace main 265d81d): nhãn chế độ Tự động chuyển sang ĐÃ CÓ; ứng dụng Windows, Android 6.12.6
(ai-workspace PR #29) có lựa chọn Tự động.
- Trang bìa; mục "Những điểm mới trong bản 0.27"; nhãn ở 4.3, 4.6, 8.3, C.5; câu về ứng dụng ở 4.3; tên tệp ở 2.8.
Ứng dụng Windows, Android vẫn là bản thử nghiệm nên giữ nhãn ĐANG PHÁT TRIỂN.
Đầu vào: TL1 bản 0.26 ĐÃ điền mục lục. Đầu ra: bản 0.27 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v027.py <TL1_v026.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import flip_label, new_section, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE, VER, OLD = "06/12/2026", "6.12.6", "6.11.30"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def para(doc, needle):
    hits = [p for p in doc.body.iter(W + "p") if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.27, bản dự thảo ngày {DATE} (cập nhật bản 0.26: chế độ Tự động đã triển khai tại AI-TECH Center, "
                 f"ứng dụng {VER})")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 f"AI Workspace Web và AI Platform nhánh main ngày {DATE} (đã triển khai tại AI-TECH Center ngày {DATE}, "
                 f"có chế độ Tự động), ứng dụng Windows và Android {VER}")
    new_section(doc, "Những điểm mới trong bản 0.26", "Những điểm mới trong bản 0.27",
                f"Chế độ Tự động đã chạy trên AI Workspace của AI-TECH Center từ ngày {DATE} nên được ghi nhãn [[ĐÃ CÓ]]; "
                "Tổ chức khác dùng được khi AI Platform và bản Web của Tổ chức đã cập nhật. Ứng dụng Windows, Android "
                f"{VER} (vẫn là bản thử nghiệm) cũng có lựa chọn Tự động:",
                "So với bản 0.25, tài liệu bổ sung chế độ Tự động",
                "Lựa chọn Tự động (AI Gateway chọn mô hình) trong danh sách mô hình",
                [("Lựa chọn Tự động (AI Gateway chọn mô hình) trong danh sách mô hình", "4.3"),
                 ("Dấu Tự động · loại câu hỏi và dòng khuyến cáo dưới câu trả lời", "4.6"),
                 ("Chế độ Tự động cho Trợ lý AI (@ai) trong Trao đổi trực tuyến", "8.3"),
                 ("Thống kê AI Tokens theo loại câu hỏi", "C.5"),
                 (f"Ứng dụng Windows, Android {VER} (bản thử nghiệm, có lựa chọn Tự động) trên trang phát hành", "2.8")])

    # ---- nhãn trạng thái chế độ Tự động
    for needle in ["Khi AI Platform của Tổ chức đã cập nhật, đầu danh sách mô hình có lựa chọn",
                   "Chỉ có khi bạn chọn chế độ Tự động",
                   "AI Gateway chọn mô hình cho từng câu hỏi @ai theo cùng quy tắc",
                   "Khi Tổ chức dùng chế độ Tự động"]:
        flip_label(doc, needle)

    # ---- 4.3 câu về ứng dụng
    p = para(doc, "AI Gateway tự chuyển sang một mô hình dự phòng")
    doc.replace_in(p, f"Ứng dụng Windows, Android {OLD} chưa có lựa chọn Tự động; bản Web có sau khi Tổ chức cập nhật.",
                   f"Bản Web và ứng dụng Windows, Android từ bản {VER} có lựa chọn Tự động; ứng dụng {OLD} trở về trước "
                   f"chưa có, hãy cài bản mới (mục 2.8).")

    # ---- 2.8 tên tệp 6.12.6
    for needle in [f"iThunder-AI-Workspace-{OLD}-Windows-x64-setup.exe", f"iThunder-AI-Workspace-{OLD}-Android.apk",
                   "Tải ở trang phát hành https://github.com", f"Tải và giải nén iThunder-AI-Workspace-{OLD}-Windows.zip",
                   f"Tải và giải nén iThunder-AI-Workspace-{OLD}-Android.zip",
                   f"Bản thử nghiệm {OLD} cho Windows và Android tải được"]:
        hits = [p for p in doc.body.iter(W + "p") if needle in doc.text_of(p)]
        for p in hits:
            for tx in p.iter(W + "t"):
                if OLD in (tx.text or ""):
                    tx.text = tx.text.replace(OLD, VER)
            doc.changes.append(f"{OLD} -> {VER}: {doc.text_of(p)[:60]}")
    left = [doc.text_of(p)[:80] for p in doc.body.iter(W + "p") if f"-{OLD}-" in doc.text_of(p)]
    if left:
        raise SystemExit(f"Còn tên tệp {OLD}: {left}")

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
