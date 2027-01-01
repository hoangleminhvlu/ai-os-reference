# -*- coding: utf-8 -*-
"""TL1 0.50, TL2 0.45, TL3 0.24 (01/01/2027): Xác thực FaceID bằng Liveness theo người dùng đã chạy tại AI-TECH, TOBOIT, VLU-CNTT, đổi nhãn
sang ĐÃ CÓ; bản Web mở lại ở ba nơi này; TL1 ghi ứng dụng 7.1.1. Không ảnh mới. Nhãn của chức năng khác (giao diện gọn, ứng dụng Linux, Apple) không đổi.
Đầu vào: thư mục chứa ba tệp .docx bản trước (ĐÃ điền mục lục). Đầu ra: <thư mục ra>/<tên>.src.docx, sau đó chạy build_toc.py.
    python update_liveness_live_20270101.py <thư mục bản trước> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import update_aitech_20261222 as base  # noqa: E402
from doc_versioning import blank_para, flip_label, new_section  # noqa: E402
from docedit import qn  # noqa: E402
from update_aitech_20261222 import T1, T2, T3, fix  # noqa: E402

DATE = "01/01/2027"
base.DATE = DATE
ORGS = "AI-TECH Center, TOBOIT, Khoa CNTT (VLU-CNTT)"
WHAT = "Xác thực FaceID bằng Liveness đã chạy tại AI-TECH, TOBOIT, VLU-CNTT"


def app_version(doc, old, new):
    """Đổi tên tệp cài đặt và câu "Bản mới nhất"; câu "từ <old>" (lúc chức năng bắt đầu có) và các mục lịch sử giữ nguyên."""
    n, head = 0, ""
    for p in doc.body.iter(qn("w:p")):
        st = p.find(".//" + qn("w:pStyle"))
        if st is not None and st.get(qn("w:val")).startswith("Heading"):
            head = doc.text_of(p)
        if head.startswith("Những điểm mới"):
            continue
        for t in p.iter(qn("w:t")):
            for a in (f"iThunder-AI-Workspace-{old}-", f"Bản mới nhất {old} "):
                if a in (t.text or ""):
                    n += t.text.count(a)
                    t.text = t.text.replace(a, a.replace(old, new))
    doc.changes.append(f"Phiên bản ứng dụng {old} -> {new}: {n} chỗ")
    return n


def tl1(src, dst):
    doc = base.start(src, "0.50", "0.49", WHAT)
    fix(doc, "AI Platform nhánh main ngày 09/12/2026, đã triển khai tại AI-TECH Center",
        ("cần AI Platform nhánh main ngày 28/12/2026 (chưa triển khai) và AI Workspace nhánh main ngày 28/12/2026 (ứng dụng chưa phát hành, "
         "bản Web chưa triển khai)",
         f"cần AI Platform nhánh main từ ngày 28/12/2026 và AI Workspace từ bản 6.12.30 hoặc bản Web từ ngày 28/12/2026 (đã có tại {ORGS}, "
         f"kiểm tra ngày {DATE}); ứng dụng Windows, Linux, Android 7.1.1 phát hành ngày {DATE}"))
    n = app_version(doc, "6.12.21", "7.1.1")
    if n != 18:
        raise SystemExit(f"Tên tệp ứng dụng: {n} chỗ, cần xem lại")
    fix(doc, "Bản Web trên trình duyệt đã đóng: trình duyệt chỉ còn trang giới thiệu",
        ("(mục 2.4).", f"(mục 2.4), trừ Tổ chức đã mở lại như {ORGS}."))
    fix(doc, "mở AI Workspace bằng trình duyệt (ở bất kỳ đường dẫn nào) chỉ thấy trang giới thiệu",
        ("không đăng nhập được. Trang này có:",
         f"không đăng nhập được (trừ {ORGS}: mở lại từ {DATE}). Trang này có:"))
    fix(doc, "Bản Web trên trình duyệt điện thoại đóng lại như trên máy tính", ("(mục 2.4)", "(mục 2.4), trừ Tổ chức đã mở lại"))
    need = "Khi Tổ chức cập nhật AI Platform (nhánh main ngày 28/12/2026, chưa triển khai), cách quét khuôn mặt thay đổi"
    flip_label(doc, need)
    fix(doc, need, ("Khi Tổ chức cập nhật AI Platform (nhánh main ngày 28/12/2026, chưa triển khai), cách quét khuôn mặt thay đổi như sau:",
                    f"Đã có tại {ORGS}; Tổ chức khác: khi Tổ chức cập nhật AI Platform. Cách quét khuôn mặt thay đổi như sau:"))
    flip_label(doc, "Khi Quản trị viên bật Xác thực FaceID bằng Liveness cho bạn (mục 2.5), mục Ảnh FaceID")
    fix(doc, "cho tài khoản của bạn (đang phát triển, chưa triển khai)", (" (đang phát triển, chưa triển khai)", ""))
    fix(doc, "Hệ thống không thấy rõ khuôn mặt trong khoảng một giây ở bước há miệng", (" (bản mới, chưa triển khai)", ""))
    fix(doc, "hoặc tài khoản đã bị thu hồi (bản mới, chưa triển khai)", (" (bản mới, chưa triển khai)", ""))
    need = "(cần AI Platform và AI Workspace nhánh main ngày 28/12/2026, chưa triển khai)"
    flip_label(doc, need)
    fix(doc, need, (need, f"(đã có tại {ORGS}; cần AI Platform nhánh main từ ngày 28/12/2026 và ứng dụng từ 6.12.30 hoặc bản Web từ ngày 28/12/2026)"))
    fix(doc, "rồi bấm Bật Liveness (đang phát triển, chưa triển khai)", (" (đang phát triển, chưa triển khai)", ""))
    new_section(doc, "Những điểm mới trong bản 0.49", "Những điểm mới trong bản 0.50",
                f"Xác thực FaceID bằng Liveness đổi nhãn sang [[ĐÃ CÓ]]: dùng được tại {ORGS}; ở Tổ chức khác, chức năng chỉ có sau khi Tổ chức "
                f"cập nhật AI Platform. Ba Tổ chức này cũng mở lại bản Web từ ngày {DATE}:",
                "So với bản 0.40, AI Workspace 6.12.21",
                "Tải tài liệu lên Kho trên điện thoại: nút kẹp giấy ở khung AI",
                [("Kiểm tra người thật bản mới; thông báo khi bạn được yêu cầu Liveness", "2.5, 9.1, 12"),
                 ("Quản trị viên bật, tắt Liveness cho người dùng", "Phụ lục C, C.2"),
                 ("Bản Web mở lại ở ba Tổ chức", "2.1, 2.4, 3.4"),
                 ("Tên tệp cài đặt của ứng dụng 7.1.1", "2.8")])
    doc.save(dst)
    return doc


def tl2(src, dst):
    doc = base.start(src, "0.45", "0.44", WHAT)
    fix(doc, "Nhánh main iThunder-AI-OS 7fd05e2 (thiết bị tin cậy, PR #18",
        ("nhánh main ngày 28/12/2026, mô tả ở mục 8.3, chưa triển khai",
         f"nhánh main ngày 28/12/2026, mô tả ở mục 8.3. Kiểm tra ngày {DATE}: AI-TECH, TOBOIT chạy iThunder-AI-OS 57eeadd, VLU-CNTT chạy "
         "iThunder-AI-OS-EDU 67372a8, cả ba dùng bản Web ai-workspace 98394f0, đã mở lại (mục 9.4); các Tổ chức khác không đổi"))
    flip_label(doc, "user.faceid.liveness.require / user.faceid.liveness.relax")
    for needle in ("off: một khung nhìn thẳng là đủ (từ bản 28/12/2026, chưa triển khai)",
                   "ở bước há miệng (1,5) (từ bản 28/12/2026, chưa triển khai)"):
        fix(doc, needle, ("(từ bản 28/12/2026, chưa triển khai)", "(từ bản 28/12/2026)"))
    need = "ai-workspace PR #52; nhánh main ngày 28/12/2026, chưa triển khai)"
    flip_label(doc, need)
    fix(doc, need, ("ngày 28/12/2026, chưa triển khai)", "ngày 28/12/2026, đã chạy tại AI-TECH, TOBOIT, VLU-CNTT)"))
    fix(doc, "Kết quả thử ngày 28/12/2026 trên máy phát triển, camera thật, một người",
        ("Chưa thử với nhiều người, điện thoại thật và máy chủ thật: nên triển khai cho một nhóm nhỏ trước.",
         f"Ngày {DATE}, người dùng đã thử bằng tài khoản thật tại AI-TECH, TOBOIT, VLU-CNTT, không báo lỗi. Chưa đo tỷ lệ đạt với nhiều người, nhiều loại điện "
         "thoại: nên bật bắt buộc Liveness cho một nhóm nhỏ trước."))
    need = "Nâng cấp lên bản ngày 28/12/2026 (Xác thực FaceID bằng Liveness theo người dùng; chưa triển khai tại Tổ chức nào)"
    fix(doc, need, ("; chưa triển khai tại Tổ chức nào)", "; đã có trong bản ngày 31/12/2026, xem hộp dưới)"))
    box = doc.find("Nâng cấp lên bản ngày 28/12/2026 (Xác thực FaceID", "tbl")
    doc.note_after(box, "Lưu ý",
                   f"Kết quả ngày {DATE} tại AI-TECH, TOBOIT, VLU-CNTT. AI Platform: AI-TECH (đã có từ trước), TOBOIT (từ 153f99d) chạy iThunder-AI-OS 57eeadd; "
                   "VLU-CNTT (từ 6bc7360) chạy iThunder-AI-OS-EDU 67372a8. Web: ai-workspace 98394f0, chạy với WEB_APP=open nên bản Web mở lại. "
                   ".env không đổi. Bản này không còn danh sách tên miền CORS mặc định, chỉ nhận FRONTEND_URL, BACKEND_URL, ORGURL và CORS_ORIGINS: "
                   "check dừng ở mã 24 và in các tên miền sẽ mất. Đủ tên miền của Tổ chức thì chạy lại với CORS_OK=1, thiếu thì thêm CORS_ORIGINS "
                   "vào .env. Sau khi chạy: gói tự kiểm tra đạt, 13/13 tệp assets/ trên trang công khai khớp gói, /api/gateway/policy trả 200, "
                   "người dùng đã thử bằng tài khoản thật, không báo lỗi. Có bản sao lưu để quay lui.", blank_template=blank_para(doc))
    flip_label(doc, "Metadata cho Kho Dữ liệu: quyền theo Kho, sửa ở kho cấp Tổ chức")      # sót từ 22/12: mục 7.8 đã là ĐÃ CÓ
    fix(doc, "PUT /users/{uid}/faceid/liveness {required}", ("(mục 8.3, chưa triển khai)", "(mục 8.3)"))
    fix(doc, "Yêu cầu Liveness theo Tổ chức, người dùng; người đặt", ("(mục 8.3, chưa triển khai)", "(mục 8.3)"))
    new_section(doc, "Những điểm mới trong bản 0.44", "Những điểm mới trong bản 0.45",
                f"Xác thực FaceID bằng Liveness theo người dùng đổi nhãn sang [[ĐÃ CÓ]]: đã chạy tại AI-TECH, TOBOIT, VLU-CNTT (kiểm tra ngày {DATE}):",
                "Giao diện AI Workspace 6.12.11 được sắp xếp lại",
                "Metadata từng tệp theo mẫu (Dublin Core, Công văn đến / đi",
                [("Nhãn của Liveness theo người dùng; kết quả thử bằng tài khoản thật", "6.6, 8.3, Phụ lục A, B"),
                 ("Kết quả triển khai 57eeadd, 67372a8, bản Web 98394f0; CORS_ORIGINS (mã 24)", "9.4"),
                 ("Đính chính: Metadata cho Kho Dữ liệu đã có từ ngày 22/12/2026", "10.1")])
    doc.save(dst)
    return doc


def tl3(src, dst):
    doc = base.start(src, "0.24", "0.23", "VLU-CNTT chạy AI Platform Bản Giáo dục 67372a8, bản Web mở lại")
    fix(doc, "Từ 13/12/2026: AI Platform và AI Workspace Bản Giáo dục, kho mã nguồn riêng",
        ("hiện chạy AI Platform Bản Giáo dục 6d059b7 (cập nhật ngày 24/12/2026) và bản Web 6.12.21 (triển khai ngày 22/12/2026)",
         f"hiện chạy AI Platform Bản Giáo dục 67372a8 và bản Web ai-workspace 98394f0, mở lại (cập nhật ngày {DATE})"))
    p = doc.find("Đêm 24/12/2026, VLU-CNTT và VLSC được cập nhật lên AI Platform Bản Giáo dục 6d059b7", "p")
    doc.para_after(p, p, f"[[ĐÃ CÓ]] Ngày {DATE}, VLU-CNTT được cập nhật lên AI Platform Bản Giáo dục 67372a8 và bản Web ai-workspace 98394f0; .env không đổi. "
                         "Bản Web mở lại: giảng viên, sinh viên có thể đăng nhập bằng trình duyệt. Có thêm Xác thực FaceID bằng Liveness theo người "
                         "dùng (TL1, mục 2.5; TL2, mục 8.3). Trợ lý AI lập trình giữ cấu hình đang bật. Người dùng đã thử bằng tài khoản thật, không "
                         "báo lỗi. VLSC không đổi.")
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    for f, name in ((tl1, T1), (tl2, T2), (tl3, T3)):
        d = f(os.path.join(src, name), os.path.join(out, name[:-5] + ".src.docx"))
        print(f.__name__, len(d.changes), "thay đổi")
