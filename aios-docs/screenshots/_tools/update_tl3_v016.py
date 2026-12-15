# -*- coding: utf-8 -*-
"""TL3 bản 0.16 (15/12/2026): thiết bị tin cậy cho điện thoại (iThunder AI Workspace EDU 6.12.15: ai-workspace-edu PR #5 + #6,
main cec9a6b, tag v6.12.15, Release v6.12.15 ở ai-workspace-edu-releases; AI Platform Bản Giáo dục: iThunder-AI-OS-EDU PR #3,
main 4632629, gói triển khai deploy-aiplatform-edu-4632629 chưa chạy tại VLU-CNTT).
- Trang bìa; hộp Lưu ý chương 1; 1.4 (đoạn ứng dụng, phần mới Đăng nhập trên điện thoại); 2.5; 5.8.
Không thêm ảnh màn hình.
Đầu vào: TL3 bản 0.15 ĐÃ điền mục lục. Đầu ra: bản 0.16 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v016.py <TL3_v015.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE = "15/12/2026"
LBL = "[[ĐANG PHÁT TRIỂN]]"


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
                 f"0.16, bản dự thảo ngày {DATE} (cập nhật bản 0.15: thiết bị tin cậy cho điện thoại)")
    r = doc.find_row(t, "Phiên bản phần mềm đối chiếu")
    doc.replace_in(t.rows[r]._tr, "phát hành ngày 14/12/2026, bản Web 6.12.14 chưa triển khai;",
                   "phát hành ngày 14/12/2026, bản Web 6.12.14 chưa triển khai; ứng dụng 6.12.15 và iThunder AI Workspace "
                   f"EDU 6.12.15 (thiết bị tin cậy cho điện thoại, AI Workspace EDU cec9a6b) phát hành ngày {DATE}, cần AI "
                   "Platform Bản Giáo dục 4632629 (gói triển khai chưa chạy);")

    box = doc.find("Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin", "tbl")
    doc.replace_in(box, "(bản mới nhất 6.12.14 ngày 14/12/2026, có giao diện gọn cho điện thoại, mục 1.4)",
                   f"(bản mới nhất 6.12.15 ngày {DATE}, có giao diện gọn và thiết bị tin cậy cho điện thoại, mục 1.4)")

    # ---- 1.4
    p = para_with(doc, "Mục Lớp Học phần có trên ứng dụng Windows, Android từ bản 6.12.8")
    doc.replace_in(p, "bản mới nhất 6.12.14 ngày 14/12/2026)", f"bản mới nhất 6.12.15 ngày {DATE})")
    bullet = para_with(doc, "Các thẻ DevOps Lab, Quản lý lớp, Lưu trữ AI-LMS, Quản trị đào tạo không hiện trên điện thoại")
    cap = para_with(doc, "Ảnh màn hình 1. Lớp Học phần trên điện thoại (sinh viên)")
    x = doc.para_after(cap, para_with(doc, "Trên điện thoại  ĐANG PHÁT TRIỂN . Từ 6.12.14"),
                       f"**Đăng nhập trên điện thoại** {LBL}. Từ ứng dụng Android 6.12.15 (cả iThunder AI Workspace EDU), "
                       "khi AI Platform của Tổ chức đã cập nhật: sau một lần quét FaceID thành công, điện thoại được tin cậy 30 "
                       "ngày, lần sau chỉ cần PassCode (TL1, mục 2.5). Chưa Tổ chức nào cập nhật, kể cả Khoa CNTT.")
    for m in ["Trong phiên đăng nhập bằng thiết bị tin cậy, ngoài các thao tác ở TL1 mục 2.5, **Nộp bài thi** (mục 2.5) và các "
              "thao tác quản trị Bản Giáo dục (học kỳ, lớp, giám sát môn, DevOps Lab, hội đồng, công bố thực tập) phải nhập "
              "lại PassCode; nhập đúng thì 10 phút sau đó không phải nhập lại.",
              "Nộp bài tập, đăng ký học phần, xem lớp, thời khóa biểu, điểm không phải nhập lại PassCode."]:
        x = doc.para_after(x, bullet, m)

    # ---- 2.5
    p = para_with(doc, "Thẻ Thi / Kiểm tra của lớp hiện các ca thi.")
    doc.replace_in(p, "Bạn không thấy đáp án; điểm hiện khi GV công bố.",
                   "Bạn không thấy đáp án; điểm hiện khi GV công bố. Đăng nhập trên điện thoại bằng thiết bị tin cậy (không "
                   "quét FaceID, mục 1.4) thì bấm Nộp bài phải nhập lại PassCode: nên nhập trước khi hết giờ.")

    # ---- 5.8
    p = para_with(doc, "Tải tệp Lưu trữ AI-LMS và thao tác quản trị được ghi nhật ký định danh.")
    doc.para_after(p, p, f"Thiết bị tin cậy {LBL}: biến TRUSTED_DEVICE_DAYS của AI Platform (mặc định 30 ngày, 0 là tắt) đặt số "
                         "ngày điện thoại được đăng nhập chỉ bằng PassCode sau một lần quét FaceID. Phiên này phải nhập lại "
                         "PassCode trước thao tác quan trọng và nộp bài thi, kể cả khi Tổ chức tắt bước nhập lại PassCode chung; "
                         "bỏ tin cậy hoặc thu hồi thiết bị kết thúc phiên ngay (TL1, mục 2.5 và Phụ lục C).")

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
