# -*- coding: utf-8 -*-
"""TL1 bản 0.25 (01/12/2026): các chức năng đã triển khai tại AI-TECH Center ngày 30/11/2026 (AI Platform iThunder-AI-OS
main 48e5f46, Web ai-workspace main d582a30) chuyển nhãn sang ĐÃ CÓ; ứng dụng 6.11.30 trên trang phát hành.
- Trang bìa; mục "Những điểm mới trong bản 0.25"; nhãn ở 4.x (mô hình theo vai trò, khung mã nguồn), 7, 8.4, C.6; tên tệp ở 2.8.
Ứng dụng Windows, Android vẫn là bản thử nghiệm nên giữ nhãn ĐANG PHÁT TRIỂN.
Đầu vào: TL1 bản 0.24 ĐÃ điền mục lục. Đầu ra: bản 0.25 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v025.py <TL1_v024.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc  # noqa: E402
from doc_versioning import flip_label, new_section, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE, VER, OLD = "01/12/2026", "6.11.30", "6.11.29"


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.25, bản dự thảo ngày {DATE} (cập nhật bản 0.24: các chức năng mới đã triển khai tại AI-TECH Center, "
                 f"ứng dụng {VER})")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm"), 1,
                 f"AI Workspace Web 6.11.30 và AI Platform 6.11.18 nhánh main ngày 30/11/2026 (đã triển khai tại AI-TECH Center "
                 f"ngày 30/11/2026), ứng dụng Windows và Android {VER}")
    new_section(doc, "Những điểm mới trong bản 0.24", "Những điểm mới trong bản 0.25",
                "So với bản 0.24, các chức năng sau đã chạy trên AI Workspace của AI-TECH Center từ ngày 30/11/2026 nên được ghi "
                "nhãn [[ĐÃ CÓ]]; Tổ chức khác dùng được khi AI Platform và bản Web của Tổ chức đã cập nhật:",
                "So với bản 0.23, câu trả lời có khung mã nguồn",
                "Khung mã nguồn trong câu trả lời: Sao chép, Tải về",
                [("Khung mã nguồn trong câu trả lời", "4.7"),
                 ("Mô hình AI theo vai trò; chọn mô hình cho Trợ lý AI trong Trao đổi trực tuyến", "4.3, 8.3"),
                 ("Lịch sử Làm việc đúng thứ tự", "7"),
                 ("Xuất DOCX, Kết thúc nhóm, Lưu trữ nhóm", "8.4, C.6"),
                 (f"Ứng dụng Windows, Android {VER} (bản thử nghiệm) trên trang phát hành", "2.8")])

    # ---- nhãn trạng thái
    for needle in ["Khi AI Gateway của Tổ chức đã cập nhật, mô hình On-Clouds", "đoạn mã (Python, SQL, JSON, Shell…) và dữ liệu như CSV", "Nội dung một phiên hiển thị theo đúng thứ tự trao đổi",
                   "Mô hình được chọn riêng cho từng hội thoại và dùng chung cho cả nhóm", "mọi thành viên tải lịch sử trao đổi về thành tệp Word",
                   "chỉ người quản lý nhóm thấy nút này", "Quản trị viên Tổ chức (admin) xem lại ở trang"]:
        flip_label(doc, needle)

    # ---- 2.8 tên tệp 6.11.30
    for needle in [f"iThunder-AI-Workspace-{OLD}-Windows-x64-setup.exe", f"iThunder-AI-Workspace-{OLD}-Android.apk",
                   "Tải ở trang phát hành https://github.com", f"Tải và giải nén iThunder-AI-Workspace-{OLD}-Windows.zip",
                   f"Tải và giải nén iThunder-AI-Workspace-{OLD}-Android.zip",
                   f"Bản thử nghiệm {OLD} cho Windows và Android tải được"]:
        hits = [p for p in doc.body.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p")
                if needle in doc.text_of(p)]
        for p in hits:
            for tx in p.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"):
                if OLD in (tx.text or ""):
                    tx.text = tx.text.replace(OLD, VER)
            doc.changes.append(f"{OLD} -> {VER}: {doc.text_of(p)[:60]}")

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
