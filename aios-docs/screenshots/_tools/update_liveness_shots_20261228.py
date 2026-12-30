# -*- coding: utf-8 -*-
"""TL1 0.49, TL2 0.44 (28/12/2026): ảnh màn hình Xác thực FaceID bằng Liveness (mock_liveness.py, shots_liveness.cjs). Nhãn không đổi.
Đầu vào: thư mục chứa hai tệp .docx bản trước (ĐÃ điền mục lục). Đầu ra: <thư mục ra>/<tên>.src.docx, sau đó chạy build_toc.py TL1 TL2.
    python update_liveness_shots_20261228.py <thư mục bản trước> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import update_aitech_20261222 as base  # noqa: E402
from doc_versioning import insert_picture, new_section, renumber_shots  # noqa: E402
from update_aitech_20261222 import T1, T2  # noqa: E402

base.DATE = "28/12/2026"
SHOT = lambda n: os.path.join(HERE, "..", n)  # noqa: E731
WHAT = "ảnh màn hình Xác thực FaceID bằng Liveness"
INTRO = "Bổ sung ảnh màn hình cho Xác thực FaceID bằng Liveness [[ĐANG PHÁT TRIỂN]] (dữ liệu mẫu, khuôn mặt là hình minh họa). Nội dung khác không đổi:"


def tl1(src, dst):
    doc = base.start(src, "0.49", "0.48", WHAT)
    cap = "Kích hoạt Trắc sinh học FaceID: bước 1/2 của kiểm tra người thật"
    for needle, img, title, width in (
            ("Khi Quản trị viên yêu cầu: Quản trị viên có thể bật Liveness cho từng người", "tl1_26_liveness_steps.png",
             "Kiểm tra người thật bản mới khi Quản trị viên yêu cầu: bước há miệng (trái) và bước quay mặt (phải) (hình minh họa)", 11.0),
            ("Yêu cầu Liveness", "tl1_28_liveness_notice.png",
             "Hồ sơ của tôi, mục Ảnh FaceID trong hồ sơ: thông báo khi Quản trị viên yêu cầu Liveness (dữ liệu mẫu)", 13.0),
            ("Xác thực FaceID bằng Liveness theo người dùng", "tl1_27_liveness_policy.png",
             "Quản trị Định danh, Xác thực FaceID bằng Liveness: trước khi bật (trên) và sau khi bật (dưới) (dữ liệu mẫu)", 11.0)):
        hits = [e for e in doc.elements() if e.tag.endswith("}p") and doc.text_of(e).startswith(needle)]
        if len(hits) != 1:
            raise SystemExit(f"'{needle}' thấy {len(hits)} đoạn")
        insert_picture(doc, hits[0], SHOT(img), title, width, cap)
    new_section(doc, "Những điểm mới trong bản 0.48", "Những điểm mới trong bản 0.49", INTRO, "So với bản 0.40, AI Workspace 6.12.21",
                "Tải tài liệu lên Kho trên điện thoại: nút kẹp giấy ở khung AI",
                [("Bước há miệng, bước quay mặt khi quét khuôn mặt", "2.5"), ("Thông báo khi bạn được yêu cầu Liveness", "9.1"),
                 ("Quản trị viên bật, tắt Liveness cho người dùng", "Phụ lục C")])
    renumber_shots(doc)
    doc.save(dst)
    return doc


def tl2(src, dst):
    doc = base.start(src, "0.44", "0.43", WHAT)
    insert_picture(doc, doc.find("Kết quả thử ngày 28/12/2026 trên máy phát triển, camera thật, một người", "p"), SHOT("tl2_08_liveness_policy.png"),
                   "Quản trị Định danh, ngăn chi tiết người dùng: đã bật Xác thực FaceID bằng Liveness (dữ liệu mẫu, khuôn mặt là hình minh họa)",
                   16.0, "Quản trị Định danh, ngăn chi tiết người dùng, mục Ảnh FaceID trong hồ sơ: ảnh kèm đánh giá chất lượng")
    new_section(doc, "Những điểm mới trong bản 0.43", "Những điểm mới trong bản 0.44", INTRO, "Giao diện AI Workspace 6.12.11 được sắp xếp lại",
                "Metadata từng tệp theo mẫu (Dublin Core, Công văn đến / đi",
                [("Quản trị viên bật Liveness trong hồ sơ người dùng", "8.3")])
    renumber_shots(doc)
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    for f, name in ((tl1, T1), (tl2, T2)):
        d = f(os.path.join(src, name), os.path.join(out, name[:-5] + ".src.docx"))
        print(f.__name__, d.changes[-1])
