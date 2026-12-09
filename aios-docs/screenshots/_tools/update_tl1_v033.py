# -*- coding: utf-8 -*-
"""TL1 bản 0.33 (09/12/2026): ứng dụng cho iPhone, iPad, máy Mac đang được build thử trên GitHub Actions (ai-workspace PR #26,
hợp nhất 09/12/2026, main afff863), chưa ký, chưa phát hành; TL2 0.31 mục 4.6 mô tả kỹ thuật. Ứng dụng Windows, Android 6.12.9
và bản Web không đổi.
- Trang bìa; "Những điểm mới trong bản 0.33"; 2.4 (trang giới thiệu); 2.8 (bảng thiết bị: iPhone, iPad ĐANG PHÁT TRIỂN, thêm
  máy Mac); 11 (Những gì sắp có); 12.1 (câu hỏi bản Web đóng).
Đầu vào: TL1 bản 0.32 ĐÃ điền mục lục. Đầu ra: bản 0.33 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v033.py <TL1_v032.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import new_section, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE, VER = "09/12/2026", "6.12.9"
APPLE = ("đang được build thử (chưa ký, chưa cài được), sẽ phát hành qua TestFlight khi Trung tâm có tài khoản Apple "
         "Developer")


def para_with(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.33, bản dự thảo ngày {DATE} (cập nhật bản 0.32: ứng dụng cho iPhone, iPad, máy Mac đang build thử)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 f"AI Platform nhánh main ngày {DATE} và AI Workspace Web nhánh main ngày {DATE} (bản Web đóng), đã triển "
                 f"khai tại AI-TECH Center và các Tổ chức ngày {DATE}; ứng dụng Windows và Android {VER} (đã gồm Bản Giáo "
                 "dục, xem TL3); ứng dụng iOS, iPadOS, macOS đang build thử, chưa phát hành")

    new_section(doc, "Những điểm mới trong bản 0.32", "Những điểm mới trong bản 0.33",
                f"So với bản 0.32, ứng dụng AI Workspace cho iPhone, iPad và máy Mac {APPLE}. Ứng dụng Windows, Android "
                f"{VER} và bản Web không đổi:",
                "So với bản 0.31, AI Platform và bản Web 6.12.9 đã được triển khai",
                "Bản Web đóng: trình duyệt chỉ còn trang giới thiệu",
                [("Ứng dụng cho iPhone, iPad, máy Mac: đang build thử, chưa phát hành", "2.4, 2.8, 11, 12.1")])

    # ---- 2.4
    p = para_with(doc, "nhập địa chỉ AI Gateway rồi đăng nhập bằng PassCode như trước. iPhone, iPad, máy Mac chưa có ứng dụng.")
    doc.replace_in(p, "iPhone, iPad, máy Mac chưa có ứng dụng.",
                   "iPhone, iPad, máy Mac chưa có ứng dụng cài được (đang build thử, mục 2.8).")
    p = para_with(doc, "iPhone, iPad, máy Mac, Linux chưa có ứng dụng.")
    doc.replace_in(p, "iPhone, iPad, máy Mac, Linux chưa có ứng dụng.",
                   "iPhone, iPad, máy Mac, Linux chưa có ứng dụng cài được; bản cho iPhone, iPad, máy Mac đang build thử "
                   "(mục 2.8).")

    # ---- 2.8
    t = doc.table("Chưa phát hành")
    r = doc.find_row(t, "iPhone, iPad (iOS)")
    doc.set_cell(t, r, 0, "iPhone, iPad (iOS, iPadOS)")
    doc.set_cell(t, r, 1, "–")
    doc.set_cell(t, r, 2, "Đang build thử, chưa phát hành [[ĐANG PHÁT TRIỂN]]")
    doc.add_row(t, ["Máy Mac (macOS 11 trở lên, Apple Silicon hoặc Intel)", "–",
                    "Đang build thử, chưa phát hành [[ĐANG PHÁT TRIỂN]]"], like=r, after=r, note="2.8: hàng máy Mac")

    # ---- 11
    t = doc.table("Microsoft Store, Google Play); ứng dụng cho iPhone, iPad")
    r = doc.find_row(t, "Microsoft Store, Google Play); ứng dụng cho iPhone, iPad")
    doc.set_cell(t, r, 0, "Ứng dụng Windows, Android phát hành chính thức (ký số, Microsoft Store, Google Play); ứng dụng cho "
                          "iPhone, iPad, máy Mac (đang build thử, phát hành qua TestFlight)")

    # ---- 12.1
    t = doc.table("Chưa có ứng dụng cho iPhone, iPad, máy Mac: dùng máy Windows 11")
    r = doc.find_row(t, "Chưa có ứng dụng cho iPhone, iPad, máy Mac: dùng máy Windows 11")
    doc.set_cell(t, r, 1, "Tổ chức của bạn đã đóng bản Web. Tải Desktop App (khuyến nghị) hoặc Mobile App ngay trên trang đó, "
                          "cài theo mục 2.8, rồi nhập địa chỉ AI Gateway hiện trên trang (nút Sao chép). Ứng dụng cho iPhone, "
                          "iPad, máy Mac chưa phát hành (đang build thử): dùng máy Windows 11 hoặc điện thoại Android, hoặc liên "
                          "hệ Quản trị viên.")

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
