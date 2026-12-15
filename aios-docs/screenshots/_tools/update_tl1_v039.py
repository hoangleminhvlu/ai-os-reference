# -*- coding: utf-8 -*-
"""TL1 bản 0.39 (15/12/2026): ảnh màn hình thiết bị tin cậy trên điện thoại; sửa tên hộp thoại thành "Xác nhận PassCode" (tên
thật trong AI Workspace 6.12.15, StepUpDialog.jsx; bản 0.38 ghi "Nhập lại PassCode").
- Trang bìa; "Những điểm mới trong bản 0.39"; 2.5 (ảnh màn hình mới, tên hộp thoại); 12.1.
Ảnh: tl1_24_trusted_device.png (hai khung điện thoại 390x844: tab Tôi, mục Thiết bị FaceID có nhãn Tin cậy đến; hộp Xác nhận
PassCode khi thêm Email trong phiên thiết bị tin cậy), chụp từ AI Workspace main 4c1f986 với AI Gateway giả lập (AI Platform
thật, EDITION=enterprise, OpenLDAP và sổ thiết bị giả lập; địa chỉ mạng mẫu thuộc dải 203.0.113.0/24 dành cho tài liệu).
Đầu vào: TL1 bản 0.38 ĐÃ điền mục lục. Đầu ra: bản 0.39 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v039.py <TL1_v038.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import insert_picture, new_section, renumber_shots, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE = "15/12/2026"
SHOT = lambda n: os.path.join(HERE, "..", n)  # noqa: E731
CAP = "Ảnh màn hình 9. "     # chú thích mẫu (ảnh Trang Kho Dữ liệu), như bản 0.37


def para_with(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def shot_width(doc, caption_needle):
    pic = doc.find(caption_needle, "p").getprevious()
    return int(next(pic.iter(qn("wp:extent"))).get("cx")) / 360000


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.39, bản dự thảo ngày {DATE} (cập nhật bản 0.38: ảnh màn hình thiết bị tin cậy, tên hộp Xác nhận PassCode)")

    new_section(doc, "Những điểm mới trong bản 0.38", "Những điểm mới trong bản 0.39",
                "So với bản 0.38, phần thiết bị tin cậy trên điện thoại có ảnh màn hình và ghi đúng tên hộp thoại:",
                "So với bản 0.37, ứng dụng Android có thiết bị tin cậy",
                "Tên tệp tải về theo bản 6.12.15",
                [("Ảnh màn hình mục Thiết bị FaceID (nhãn Tin cậy đến, nút Bỏ tin cậy) và hộp Xác nhận PassCode", "2.5"),
                 ("Tên hộp thoại là Xác nhận PassCode (bản 0.38 ghi Nhập lại PassCode)", "2.5, 12.1")])

    # ---- 2.5: tên hộp thoại + ảnh màn hình
    p = para_with(doc, "vì lần đăng nhập này không quét khuôn mặt, các thao tác quan trọng")
    ts = list(p.iter(qn("w:t")))       # mục "Nhập lại PassCode" giữ nguyên; tên hộp ở run sau "... hiện hộp "
    i = next(k for k, x in enumerate(ts) if (x.text or "").endswith("hiện hộp "))
    assert ts[i + 1].text == "Nhập lại PassCode", ts[i + 1].text
    ts[i + 1].text = "Xác nhận PassCode"
    doc.changes.append("2.5: tên hộp Nhập lại PassCode -> Xác nhận PassCode")
    last = para_with(doc, "xem, bỏ tin cậy điện thoại ở mục Thiết bị FaceID (mục 9.1)")
    insert_picture(doc, last, SHOT("tl1_24_trusted_device.png"),
                   "Thiết bị tin cậy trên điện thoại: mục Thiết bị FaceID ở tab Tôi (nhãn Tin cậy đến, nút Bỏ tin cậy) và hộp "
                   "Xác nhận PassCode trước thao tác quan trọng (dữ liệu mẫu)",
                   shot_width(doc, CAP) * 0.6, CAP)

    # ---- 12.1
    t = doc.table("Tôi không nhận được PassCode?")
    r = doc.find_row(t, "Hộp Nhập lại PassCode hiện ra khi tải tệp, quản trị?")
    doc.set_cell(t, r, 0, "Hộp Xác nhận PassCode hiện ra khi tải tệp, quản trị?", code=False)

    renumber_shots(doc)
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
