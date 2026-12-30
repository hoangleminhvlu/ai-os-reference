# -*- coding: utf-8 -*-
"""TL1 bản 0.32 (09/12/2026): gói triển khai 6.12.9 dùng chung (AI Platform iThunder-AI-OS main c6a5060, Web ai-workspace
main 8e47a30) đã chạy tại AI-TECH Center và các Tổ chức khác ngày 09/12/2026, không ghi nhận lỗi (người dùng báo; đã đối
chiếu từ bên ngoài aiwork.is-tech.vn, aigate.is-tech.vn, ai-tech.vlu.edu.vn khớp từng tệp Web 8e47a30).
Đổi nhãn ĐANG PHÁT TRIỂN -> ĐÃ CÓ (người dùng chọn): bản Web đóng + mở lại bằng WEB_APP_ACCESS; ứng dụng Windows, Android
6.12.9 (2.1, 2.5, 2.8, Cỡ chữ, điện thoại); khóa API On-Clouds (4.x, C.x). Các dòng "Những điểm mới" của bản cũ giữ nguyên.
- Trang bìa; mục "Những điểm mới trong bản 0.32"; 2.1; 2.4; 2.5; 2.8 (đoạn dẫn, tên tệp, hộp Lưu ý, Bước 2, chú thích ảnh);
  phần điện thoại; 4.x On-Clouds; C.x tab AI On-Clouds; 12.x.
Đầu vào: TL1 bản 0.31 ĐÃ điền mục lục. Đầu ra: bản 0.32 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v032.py <TL1_v031.docx> <thư mục ra>"""
import copy
import os
import sys

from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import new_section, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE, VER = "09/12/2026", "6.12.9"


def para_with(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def flip(doc, needle, old="ĐANG PHÁT TRIỂN", new="ĐÃ CÓ"):
    """flip_label cho đoạn chứa needle VÀ còn nhãn old (needle như tên tệp xuất hiện cả ở đoạn không có nhãn)."""
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p) and old in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"flip: '{needle[:60]}' thấy {len(hits)} đoạn có nhãn")
    r = [r for r in hits[0].findall(qn("w:r")) if doc.text_of(r).strip() == old][0]
    for x in list(r):
        r.remove(x)
    r.append(copy.deepcopy(doc.label_rpr[new]))
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = f" {new} "
    r.append(t)
    doc.changes.append(f"Nhãn {old} -> {new}: {needle[:60]}")


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.32, bản dự thảo ngày {DATE} (cập nhật bản 0.31: bản Web đóng, ứng dụng Windows, Android {VER} và khóa "
                 "API On-Clouds đã triển khai, nhãn ĐÃ CÓ)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 f"AI Platform nhánh main ngày {DATE} và AI Workspace Web nhánh main ngày {DATE} (bản Web đóng), đã triển "
                 f"khai tại AI-TECH Center và các Tổ chức ngày {DATE}; ứng dụng Windows và Android {VER} (đã gồm Bản Giáo "
                 "dục, xem TL3)")
    r = doc.find_row(t, "Dự thảo để góp ý.")
    doc.set_cell(t, r, 1, "Dự thảo để góp ý. Cần rà soát trên hệ thống đang vận hành.")

    new_section(doc, "Những điểm mới trong bản 0.31", "Những điểm mới trong bản 0.32",
                f"So với bản 0.31, AI Platform và bản Web 6.12.9 đã được triển khai tại AI-TECH Center và các Tổ chức ngày "
                f"{DATE}; người dùng đăng nhập bằng ứng dụng Windows, Android {VER}. Các chức năng sau chuyển nhãn sang "
                "[[ĐÃ CÓ]]:",
                "So với bản 0.30, ứng dụng Windows, Android 6.12.9",
                "Lần đầu mở ứng dụng: nhập địa chỉ AI Gateway",
                [("Bản Web đóng: trình duyệt chỉ còn trang giới thiệu, tải ứng dụng, tài liệu; mở lại cho từng Tổ chức "
                  "bằng WEB_APP_ACCESS", "2.1, 2.4"),
                 (f"Ứng dụng Windows, Android {VER}: tự nhập địa chỉ AI Gateway, khóa thiết bị và mã xác nhận Email, Cỡ chữ",
                  "2.4, 2.5, 2.8"),
                 ("Mô hình On-Clouds theo khóa API do Quản trị viên nhập", "4.3, C")])

    # ---- nhãn trạng thái (các dòng "Những điểm mới" của bản cũ giữ nguyên)
    for needle in ["Máy tính Windows 11 hoặc điện thoại Android cài ứng dụng AI Workspace (mục 2.8)",
                   "Từ khi Tổ chức cập nhật bản Web mới, mở AI Workspace", "Mở lại bản Web cho Tổ chức",
                   "Khi dùng ứng dụng AI Workspace cho Windows hoặc Android (mục 2.8)",
                   "Trên ứng dụng Windows, Android từ bản 6.11.23",
                   "Xác nhận thiết bị mới trên ứng dụng (từ bản 6.11.23)",
                   "Ngoài trình duyệt web, bạn có thể dùng AI Workspace như một ứng dụng cài",
                   f"iThunder-AI-Workspace-{VER}-Windows-x64-setup.exe", f"iThunder-AI-Workspace-{VER}-Android.apk",
                   "Cuối thanh bên trái (và cuối danh sách hội thoại của Trao đổi trực tuyến) có hai nút: Cỡ chữ",
                   "Trên điện thoại, dùng ứng dụng AI Workspace cho Android (mục 2.8)",
                   "Mô hình On-Clouds chỉ xuất hiện khi Quản trị viên đã nhập khóa API",
                   "Tab AI On-Clouds"]:
        flip(doc, needle)

    # ---- 2.1, 2.4: bản Web đã đóng (không còn "khi Tổ chức đã cập nhật")
    p = para_with(doc, "Máy tính Windows 11 hoặc điện thoại Android cài ứng dụng AI Workspace (mục 2.8)")
    doc.replace_in(p, ". Bản Web trên trình duyệt đang đóng lại: khi Tổ chức đã cập nhật, trình duyệt chỉ còn trang giới thiệu "
                      "và tải ứng dụng (mục 2.4).",
                   ". Bản Web trên trình duyệt đã đóng: trình duyệt chỉ còn trang giới thiệu và tải ứng dụng (mục 2.4).")
    p = para_with(doc, "Từ khi Tổ chức cập nhật bản Web mới, mở AI Workspace")
    doc.replace_in(p, ". Từ khi Tổ chức cập nhật bản Web mới, mở AI Workspace bằng trình duyệt",
                   f". Từ ngày {DATE}, mở AI Workspace bằng trình duyệt")
    p = para_with(doc, "Cài ứng dụng theo mục 2.8, mở ứng dụng, chọn hoặc nhập địa chỉ AI Gateway")
    doc.replace_in(p, "chọn hoặc nhập địa chỉ AI Gateway", "nhập địa chỉ AI Gateway")

    # ---- 2.8
    p = para_with(doc, f"Bản thử nghiệm {VER} cho Windows và Android tải được")
    doc.replace_in(p, f"Bản thử nghiệm {VER} cho Windows và Android tải được", f"Bản {VER} cho Windows và Android tải được")
    box = doc.find("Bản thử nghiệm đã được kiểm tra cài đặt, gỡ cài đặt", "tbl")
    doc.set_note(box,
                 f"Bản {VER} đã được kiểm tra cài đặt, gỡ cài đặt, cài bản mới đè lên bản cũ, nhập địa chỉ AI Gateway và ghi "
                 f"nhớ sau đăng nhập (Windows 11, máy ảo Android 16). Từ ngày {DATE}, AI-TECH Center và các Tổ chức đã cập "
                 "nhật AI Platform và đóng bản Web; người dùng đăng nhập bằng ứng dụng, không ghi nhận lỗi. Bộ cài Windows "
                 "chưa được ký số (Bước 2); ứng dụng chưa có trên Microsoft Store, Google Play. Nếu gặp lỗi, hãy báo Quản trị "
                 "viên kèm ảnh chụp màn hình và phiên bản ứng dụng.")
    p = para_with(doc, "Mở tệp cài đặt. Bản thử nghiệm chưa được ký số")
    doc.replace_in(p, "Bản thử nghiệm chưa được ký số", "Bộ cài chưa được ký số")
    for needle in [f"Ứng dụng AI Workspace {VER} trên Windows 11 (bản thử nghiệm), lần đầu mở",
                   f"Ứng dụng AI Workspace {VER} trên Android (bản thử nghiệm): lần đầu mở"]:
        doc.replace_in(para_with(doc, needle), " (bản thử nghiệm)", "")

    # ---- 12.x
    p = para_with(doc, "Bản thử nghiệm chưa được ký số. Nếu tệp do Tổ chức cung cấp")
    doc.replace_in(p, "Bản thử nghiệm chưa được ký số", "Bộ cài chưa được ký số")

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
