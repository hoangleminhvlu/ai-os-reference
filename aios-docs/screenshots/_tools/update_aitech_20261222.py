# -*- coding: utf-8 -*-
"""TL1 0.44, TL2 0.37, TL3 0.19 (22/12/2026): AI-TECH Center chạy AI Platform Bản Doanh nghiệp 7fd05e2 và bản Web 6.12.21 từ ngày
22/12/2026. Đính chính bản 0.43 / 0.36 / 0.18: AI-TECH Center đã có thiết bị tin cậy, Metadata từ ngày 16/12/2026 (4253051); các Tổ
chức còn lại chưa xác nhận phiên bản AI Platform.
Đầu vào: thư mục chứa ba tệp .docx bản trước (ĐÃ điền mục lục). Đầu ra: <thư mục ra>/<tên>.src.docx, sau đó chạy build_toc.py.
    python update_aitech_20261222.py <thư mục bản trước> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, new_section, unfill_toc  # noqa: E402
from update_tl1_v041 import T1  # noqa: E402
from update_tl3_v017 import T3  # noqa: E402
from update_v034 import T2  # noqa: E402

DATE = "22/12/2026"
OTHER = "Tổ chức khác: hỏi Quản trị viên"


def fix(doc, needle, *pairs):
    """Sửa trong đúng một đoạn (kể cả đoạn trong bảng) chứa needle."""
    ps = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(ps) != 1:
        raise SystemExit(f"'{needle[:70]}' thấy {len(ps)} đoạn")
    for old, new in pairs:
        doc.replace_in(ps[0], old, new)


def start(src, version, prev, what):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1, f"{version}, bản dự thảo ngày {DATE} (cập nhật bản {prev}: {what})")
    return doc


def tl1(src, dst):
    doc = start(src, "0.44", "0.43", "AI-TECH Center đã có thiết bị tin cậy, Metadata, nhận dạng chữ OCR")
    fix(doc, "AI Platform nhánh main ngày 09/12/2026, đã triển khai tại AI-TECH Center",
        (f"triển khai ngày {DATE}), các Tổ chức khác chưa triển khai;",
         f"triển khai ngày {DATE}) và AI-TECH Center (từ ngày 16/12/2026), các Tổ chức khác chưa xác nhận;"),
        ("từ ngày 16/12/2026 (đã triển khai tại Khoa CNTT);",
         f"từ ngày 16/12/2026 (Khoa CNTT) hoặc Bản Doanh nghiệp nhánh main ngày {DATE} (AI-TECH Center);"),
        (f"(đã triển khai tại Khoa CNTT ngày {DATE}, các Tổ chức khác đang dùng bản Web 6.12.16);",
         f"(đã triển khai tại Khoa CNTT và AI-TECH Center ngày {DATE}, các Tổ chức khác dùng bản Web 6.12.16);"),
        (f"Bản Doanh nghiệp nhánh main ngày {DATE} (chưa triển khai);",
         f"Bản Doanh nghiệp nhánh main ngày {DATE} (đã triển khai tại AI-TECH Center);"))
    fix(doc, "Từ 6.12.16, khung AI Workspace của Tổ chức có thêm nhãn", ("(như Khoa CNTT;", "(như Khoa CNTT, AI-TECH Center;"))
    fix(doc, "Từ ứng dụng Android 6.12.15, khi AI Platform của Tổ chức đã cập nhật",
        (f"(Khoa CNTT đã có, kiểm tra ngày {DATE}; các Tổ chức khác chưa cập nhật)",
         f"(Khoa CNTT, AI-TECH Center đã có, kiểm tra ngày {DATE}; {OTHER})"))
    fix(doc, f"(OCR; Khoa CNTT có từ ngày {DATE})", ("OCR; Khoa CNTT có từ", "OCR; Khoa CNTT, AI-TECH Center có từ"))
    fix(doc, "Metadata là phần mô tả một tệp: tiêu đề, tác giả",
        (f"Khoa CNTT đã cập nhật (kiểm tra ngày {DATE}); các Tổ chức khác chưa cập nhật.",
         f"Khoa CNTT, AI-TECH Center đã cập nhật (kiểm tra ngày {DATE}); {OTHER}."))
    fix(doc, "(mục 5.2): Khoa CNTT đã có", ("Khoa CNTT đã có, các Tổ chức khác", "Khoa CNTT, AI-TECH Center đã có, các Tổ chức khác"))
    fix(doc, "ở địa chỉ công khai /api/org/info của AI Platform để ẩn, hiện từng mục",
        (f"ngày {DATE} (chưa triển khai);", f"ngày {DATE} (đã chạy tại AI-TECH Center);"))
    fix(doc, "nhận dạng chữ trong ảnh chụp và trang PDF quét để RAG, chạy On-Premise",
        (f"ngày {DATE} (chưa triển khai)", f"ngày {DATE} (chạy tại AI-TECH Center từ ngày {DATE}, dùng Tesseract)"))
    new_section(doc, "Những điểm mới trong bản 0.43", "Những điểm mới trong bản 0.44",
                f"AI-TECH Center đã cập nhật AI Platform Bản Doanh nghiệp và bản Web 6.12.21 ngày {DATE}, nên có thêm nhận dạng chữ (OCR). "
                "Bản 0.43 ghi chưa đúng về AI-TECH Center: Metadata và thiết bị tin cậy đã có ở đây từ ngày 16/12/2026:",
                "So với bản 0.40, AI Workspace 6.12.21",
                "Tải tài liệu lên Kho trên điện thoại: nút kẹp giấy ở khung AI",
                [("Nhận dạng chữ (OCR) tại AI-TECH Center", "5.2, 11, Phụ lục C"),
                 ("Đính chính: thiết bị tin cậy, Metadata tại AI-TECH Center", "2.5, 5.8")])
    doc.save(dst)
    return doc


def tl2(src, dst):
    doc = start(src, "0.37", "0.36", "Bản Doanh nghiệp 7fd05e2 đã triển khai tại AI-TECH Center")
    both = "đã chạy ở Bản Giáo dục và Bản Doanh nghiệp)"
    fix(doc, "Nhánh main iThunder-AI-OS 7fd05e2 (thiết bị tin cậy, PR #18",
        ("mô tả ở mục 7.8, chưa triển khai.", "mô tả ở mục 7.8, có trong 4253051, 7fd05e2."),
        ("mô tả ở mục 6.4, 7.9, chưa triển khai; gói triển khai đã chuẩn bị (mục 9.4).",
         f"mô tả ở mục 6.4, 7.9, đã triển khai tại AI-TECH Center cùng bản Web 6.12.21 ngày {DATE} (mục 9.4; trước đó chạy 4253051 từ "
         "ngày 16/12/2026, đã có thiết bị tin cậy và Metadata)."),
        ("các Tổ chức khác dùng bản Web 6.12.16", "các Tổ chức khác dùng bản Web 6.12.16, phiên bản AI Platform chưa xác nhận"))
    fix(doc, "Thiết bị tin cậy (iThunder-AI-OS PR #18;",
        ("đã chạy ở Bản Giáo dục tại VLU-CNTT, Bản Doanh nghiệp chưa triển khai)",
         "đã chạy ở Bản Giáo dục tại VLU-CNTT, Bản Doanh nghiệp tại AI-TECH Center)"))
    fix(doc, "Metadata theo mẫu cho từng tệp Kho Dữ liệu (tác giả", ("đã chạy ở Bản Giáo dục)", both))
    fix(doc, "Có OCR lấy chữ từ ảnh, PDF quét", ("đã chạy ở Bản Giáo dục)", both))
    fix(doc, "47 định dạng mặc định). Chỉ tệp PDF",
        ("đã chạy ở Bản Giáo dục tại VLU-CNTT; Bản Doanh nghiệp chưa triển khai, gói triển khai đã chuẩn bị (mục 9.4).",
         "đã chạy ở Bản Giáo dục tại VLU-CNTT và Bản Doanh nghiệp tại AI-TECH Center (mục 9.4). Bảng iAIP_data_meta_* được tạo ở lần "
         "dùng đầu tiên."))
    fix(doc, "AI Platform nhận dạng chữ trong ảnh chụp và trang PDF quét từ văn bản giấy để nạp vào Kho Tri thức",
        (f"Bản Giáo dục chạy tại VLU-CNTT từ ngày {DATE}; Bản Doanh nghiệp chưa triển khai, gói triển khai đã chuẩn bị (mục 9.4).",
         f"Từ ngày {DATE}, Bản Giáo dục chạy tại VLU-CNTT, Bản Doanh nghiệp chạy tại AI-TECH Center (mục 9.4)."))
    fix(doc, "Chất lượng: thử trên máy phát triển với Tesseract 5.5.0",
        (". Chưa thử văn bản giấy quét thật", "; tại AI-TECH Center, Tesseract cũng đọc đúng một ảnh mẫu. Chưa thử văn bản giấy quét thật"))
    fix(doc, "Nâng cấp lên bản ngày 22/12/2026 (OCR, thiết bị tin cậy, Metadata; iThunder-AI-OS 7fd05e2",
        ("chưa triển khai tại Tổ chức Bản Doanh nghiệp nào)", "đã triển khai tại AI-TECH Center)"),
        ("; chưa thử trên máy chủ Tổ chức.", "."))
    box = doc.find("Đã triển khai ngày 22/12/2026 tại VLU-CNTT bằng gói Bản Giáo dục", "tbl")
    doc.note_after(box, "Lưu ý",
                   f"Đã triển khai ngày {DATE} tại AI-TECH Center bằng gói Bản Doanh nghiệp (iThunder-AI-OS 7fd05e2, thay bản 4253051), rồi "
                   "gói Web 6.12.21 (thay bản 6.12.16, bản Web đóng); đây là mẫu cho các Tổ chức Bản Doanh nghiệp khác: chạy check, rồi "
                   "apply, AI Platform trước, Web sau. Gói không sửa .env. Sau khi chạy: gói tự kiểm tra đạt; /api/org/info trả edition = "
                   "enterprise, features có comm, mcp_server, ocr; WebSocket kết nối được; nhật ký không có lỗi. Phiên bản đang chạy của "
                   "từng Tổ chức chỉ xác định được bằng lệnh check trên máy chủ; /api/org/info không có edition chỉ cho biết bản cũ hơn "
                   "7fd05e2. Chưa thử bằng tài khoản người dùng thật sau khi cập nhật.", blank_template=blank_para(doc))
    fix(doc, "sổ đăng ký kho, lưu trữ và khôi phục, OCR", ("đã chạy ở Bản Giáo dục)", both))
    fix(doc, "đoạn kèm tên tài liệu và mục; OCR (đã chạy", ("đã chạy ở Bản Giáo dục)", both))
    fix(doc, "(mục 7.8, đã chạy ở Bản Giáo dục): mẫu dùng được", ("đã chạy ở Bản Giáo dục)", both))
    new_section(doc, "Những điểm mới trong bản 0.36", "Những điểm mới trong bản 0.37",
                f"Ngày {DATE}, AI-TECH Center cập nhật AI Platform Bản Doanh nghiệp 7fd05e2 và bản Web 6.12.21. Đính chính bản 0.36: thiết bị "
                "tin cậy và Metadata đã chạy tại AI-TECH Center từ ngày 16/12/2026 (4253051):",
                "Giao diện AI Workspace 6.12.11 được sắp xếp lại",
                "Metadata từng tệp theo mẫu (Dublin Core, Công văn đến / đi",
                [("Kết quả triển khai Bản Doanh nghiệp tại AI-TECH Center, mẫu cho các Tổ chức khác", "9.4"),
                 ("OCR, thiết bị tin cậy, Metadata đã chạy ở cả hai bản", "6.4, 7.8, 7.9")])
    doc.save(dst)
    return doc


def tl3(src, dst):
    doc = start(src, "0.19", "0.18", "Bản Doanh nghiệp tại AI-TECH Center đã có thiết bị tin cậy, OCR")
    fix(doc, "Bản Doanh nghiệp nhận thêm thiết bị tin cậy và OCR ở nhánh main",
        (f"ở nhánh main ngày {DATE}, chưa triển khai.", f"(đã chạy tại AI-TECH Center ngày {DATE})."))
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    for f, name in ((tl1, T1), (tl2, T2), (tl3, T3)):
        d = f(os.path.join(src, name), os.path.join(out, name[:-5] + ".src.docx"))
        print(f.__name__, len(d.changes), "thay đổi")
