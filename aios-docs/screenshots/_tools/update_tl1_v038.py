# -*- coding: utf-8 -*-
"""TL1 bản 0.38 (15/12/2026): thiết bị tin cậy cho điện thoại (AI Workspace 6.12.15: ai-workspace PR #44 + #45, main 4c1f986,
Release v6.12.15; ứng dụng EDU 6.12.15: ai-workspace-edu PR #5 + #6, main cec9a6b; AI Platform: iThunder-AI-OS PR #18, main
4253051; iThunder-AI-OS-EDU PR #3, main 4632629). AI Platform có thiết bị tin cậy chưa triển khai tại Tổ chức nào.
- Trang bìa; "Những điểm mới trong bản 0.38"; 2.4 (Bước 3); 2.5 (phần mới Thiết bị tin cậy trên điện thoại); 2.8 (tên tệp
  6.12.15); 9.1 (bảng Hồ sơ, đoạn Bỏ tin cậy, hộp Lưu ý thu hồi); 12.1; 12.2; Phụ lục C (đoạn mới, C.2); Phụ lục D.
Không thêm ảnh màn hình.
Đầu vào: TL1 bản 0.37 ĐÃ điền mục lục. Đầu ra: bản 0.38 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v038.py <TL1_v037.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import new_section, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE = "15/12/2026"
LBL = "[[ĐANG PHÁT TRIỂN]]"
STEP_UP = ("thao tác quản trị; tải về, xuất tệp của Kho và lịch sử nhóm; xóa tệp Kho; kết thúc nhóm; thu hồi, khôi phục thiết "
           "bị; thêm Email; hỏi mô hình On-Clouds với dữ liệu Kho nội bộ")


def para_with(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def cell_replace(doc, t, needle, col, old, new):
    r = doc.find_row(t, needle)
    text = doc.text_of(t.cell(r, col)._tc)
    assert old in text, (needle, old)
    doc.set_cell(t, r, col, text.replace(old, new), code=False)


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.38, bản dự thảo ngày {DATE} (cập nhật bản 0.37: thiết bị tin cậy cho điện thoại)")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1,
                 "Metadata của Kho Dữ liệu (AI Platform nhánh main ngày 11/12/2026) chưa triển khai; AI Workspace nhánh main "
                 "ngày 14/12/2026; ứng dụng Windows, Linux, Android 6.12.14 (giao diện gọn cho điện thoại) phát hành ngày "
                 "14/12/2026, bản Web 6.12.14 chưa triển khai; ứng dụng iThunder AI Workspace EDU 6.12.14",
                 "Metadata của Kho Dữ liệu (AI Platform nhánh main ngày 11/12/2026) và thiết bị tin cậy (AI Platform nhánh main "
                 f"ngày 14/12/2026) chưa triển khai; AI Workspace nhánh main ngày {DATE}; ứng dụng Windows, Linux, Android "
                 "6.12.14 (giao diện gọn cho điện thoại) phát hành ngày 14/12/2026 và 6.12.15 (thiết bị tin cậy cho điện "
                 f"thoại) phát hành ngày {DATE}, bản Web 6.12.14 chưa triển khai; ứng dụng iThunder AI Workspace EDU 6.12.15")

    new_section(doc, "Những điểm mới trong bản 0.37", "Những điểm mới trong bản 0.38",
                f"So với bản 0.37, ứng dụng Android có thiết bị tin cậy {LBL}: có trong ứng dụng 6.12.15 (phát hành ngày "
                f"{DATE}), dùng được khi AI Platform của Tổ chức đã cập nhật (chưa Tổ chức nào cập nhật). Máy tính và bản "
                "Web không đổi:",
                "So với bản 0.36, AI Workspace có giao diện gọn cho điện thoại",
                "Tên tệp tải về theo bản 6.12.14",
                [("Sau một lần quét FaceID, điện thoại được tin cậy 30 ngày: đăng nhập chỉ cần PassCode", "2.4, 2.5"),
                 ("Phiên đăng nhập bằng thiết bị tin cậy phải nhập lại PassCode trước thao tác quan trọng", "2.5, 12.2"),
                 ("Nhãn Tin cậy đến, Thiết bị này; nút Bỏ tin cậy ở mục Thiết bị FaceID", "9.1, Phụ lục C"),
                 ("Tên tệp tải về theo bản 6.12.15", "2.8")])

    # ---- 2.4 Bước 3
    p = para_with(doc, "Nếu thời hạn miễn quét (PassTime) còn hiệu lực, bạn vào thẳng AI Workspace")
    doc.replace_in(p, "Nếu không, màn hình quét khuôn mặt sẽ hiện ra.",
                   "Trên điện thoại đang được tin cậy (mục 2.5), bạn cũng vào thẳng sau khi nhập PassCode. Nếu không, màn "
                   "hình quét khuôn mặt sẽ hiện ra.")

    # ---- 2.5: Thiết bị tin cậy trên điện thoại (sau đoạn PassTime)
    p = para_with(doc, "PassTime là khoảng thời gian được miễn quét khuôn mặt sau lần xác thực gần nhất")
    bullet = para_with(doc, "Xem: bấm tên tệp hoặc biểu tượng con mắt.")
    x = doc.para_after(p, p,
                       f"**Thiết bị tin cậy trên điện thoại** {LBL}. Từ ứng dụng Android 6.12.15, khi AI Platform của Tổ "
                       "chức đã cập nhật: sau một lần quét FaceID thành công trên điện thoại đã đăng ký (đã xác nhận qua Email "
                       "như dưới đây), điện thoại được tin cậy 30 ngày (Tổ chức có thể đặt số ngày khác hoặc tắt chức năng).")
    for m in ["**Đăng nhập**: trong thời hạn tin cậy, bạn chỉ nhập PassCode, không phải bật camera, kể cả khi PassTime đã hết. "
              "Mỗi lần quét FaceID lại trên điện thoại đó, thời hạn được tính lại từ đầu. Đăng xuất vẫn giữ tin cậy.",
              f"**Nhập lại PassCode**: vì lần đăng nhập này không quét khuôn mặt, các thao tác quan trọng ({STEP_UP}) hiện "
              "hộp **Nhập lại PassCode**. Nhập đúng thì thao tác tiếp tục; trong 10 phút sau đó không phải nhập lại.",
              "**Chỉ điện thoại**: ứng dụng Windows, Linux và bản Web vẫn quét FaceID như trước (theo PassTime). Với AI "
              "Gateway chưa cập nhật, ứng dụng 6.12.15 đăng nhập bằng FaceID như bản 6.12.14.",
              "**Bỏ tin cậy, thu hồi**: xem, bỏ tin cậy điện thoại ở mục Thiết bị FaceID (mục 9.1). Bỏ tin cậy hoặc thu hồi "
              "thì phiên đang mở bằng thiết bị tin cậy kết thúc ngay; lần đăng nhập sau phải quét FaceID."]:
        x = doc.para_after(x, bullet, m)

    # ---- 2.8: tên tệp tải về
    n = 0
    for el in doc.body.iter(qn("w:t")):
        if el.text and "iThunder-AI-Workspace-6.12.14-" in el.text:
            el.text = el.text.replace("iThunder-AI-Workspace-6.12.14-", "iThunder-AI-Workspace-6.12.15-")
            n += 1
    assert n >= 6, n
    doc.changes.append(f"2.8: tên tệp 6.12.14 -> 6.12.15 ({n} chỗ)")

    # ---- 9.1
    t = doc.table("Xem các máy tính, điện thoại đã đăng ký")
    cell_replace(doc, t, "Xem các máy tính, điện thoại đã đăng ký", 1,
                 "khôi phục khi thu hồi nhầm (xem bên dưới).",
                 "khôi phục khi thu hồi nhầm; bỏ tin cậy điện thoại (xem bên dưới).")
    p = para_with(doc, "Bước 3Thu hồi nhầm: bấm Khôi phục.")
    doc.para_after(p, para_with(doc, "Xem và thu hồi thiết bị FaceID. Danh sách gồm các ứng dụng"),
                   f"**Điện thoại tin cậy** {LBL}. Điện thoại đang được tin cậy (mục 2.5) có nhãn **Tin cậy đến** kèm ngày "
                   "hết hạn; điện thoại bạn đang dùng có nhãn **Thiết bị này**. Bấm **Bỏ tin cậy** để lần đăng nhập sau trên "
                   "điện thoại đó phải quét FaceID (không cần nhập lại PassCode); bỏ tin cậy chính điện thoại đang dùng thì "
                   "phiên kết thúc ngay.")
    box = doc.find("Lưu ý. Thu hồi không ngắt phiên đang mở", "tbl")
    doc.replace_in(box, "Thu hồi không ngắt phiên đang mở và thời hạn PassTime còn lại.",
                   "Thu hồi không ngắt phiên đang mở và thời hạn PassTime còn lại, trừ phiên đăng nhập bằng thiết bị tin cậy "
                   "(mục 2.5): phiên đó kết thúc ngay.")

    # ---- 12.1
    t = doc.table("Tôi không nhận được PassCode?")
    r = doc.find_row(t, "Máy tính bảng hiện thanh tab dưới cùng, thiếu chức năng?")
    r = doc.add_row(t, ["Điện thoại không còn hỏi quét khuôn mặt?",
                        "Điện thoại đang được tin cậy (từ 6.12.15, khi AI Platform của Tổ chức đã cập nhật): chỉ cần PassCode "
                        "tới ngày ghi ở nhãn Tin cậy đến. Muốn quét lại mỗi lần: Bỏ tin cậy ở mục Thiết bị FaceID (mục 2.5, "
                        "9.1)."], like=r, after=r)
    doc.add_row(t, ["Hộp Nhập lại PassCode hiện ra khi tải tệp, quản trị?",
                    "Bạn đăng nhập bằng thiết bị tin cậy, không quét khuôn mặt: thao tác quan trọng phải nhập lại PassCode, "
                    "có hiệu lực 10 phút (mục 2.5)."], like=r, after=r)

    # ---- 12.2
    t = doc.table("Thiết bị này đã bị thu hồi quyền đăng nhập FaceID...")
    r = doc.find_row(t, "Thiết bị này đã bị thu hồi quyền đăng nhập FaceID...")
    r = doc.add_row(t, ["Bạn đăng nhập bằng thiết bị tin cậy (không quét FaceID): hãy nhập lại PassCode...",
                        "Thao tác quan trọng trong phiên đăng nhập bằng thiết bị tin cậy.",
                        "Nhập PassCode vào hộp hiện ra (mục 2.5)."], like=r, after=r)
    doc.add_row(t, ["Phiên xác nhận PassCode đã hết hạn...",
                    "Đã quá 10 phút từ lần nhập lại PassCode.",
                    "Nhập lại PassCode."], like=r, after=r)

    # ---- Phụ lục C
    p = para_with(doc, "Quản trị trên điện thoại  ĐANG PHÁT TRIỂN . Từ 6.12.14, điện thoại dùng giao diện gọn")
    doc.para_after(p, p, f"**Thiết bị tin cậy** {LBL}. Khi AI Platform đã cập nhật, điện thoại quét FaceID thành công được tin "
                         "cậy 30 ngày (mục 2.5). Số ngày do kỹ sư vận hành đặt bằng biến TRUSTED_DEVICE_DAYS của AI Platform "
                         "(0 là tắt). Trong Quản trị Định danh, hồ sơ chi tiết, mục Thiết bị FaceID có nhãn Tin cậy đến và nút "
                         "Bỏ tin cậy cho từng điện thoại. Phiên đăng nhập bằng thiết bị tin cậy phải nhập lại PassCode trước "
                         "mọi thao tác quản trị, kể cả khi Tổ chức tắt bước nhập lại PassCode chung.")
    t = doc.table("Hồ sơ chi tiết, mục Thiết bị FaceID: Thu hồi (nhập lại PassCode), rồi Cấp lại PassCode.")
    cell_replace(doc, t, "Hồ sơ chi tiết, mục Thiết bị FaceID: Thu hồi", 1,
                 "Đăng ký, thu hồi, khôi phục thiết bị đều được ghi nhật ký.",
                 "Thu hồi cũng bỏ tin cậy và kết thúc phiên đăng nhập bằng thiết bị tin cậy. Đăng ký, thu hồi, khôi phục, "
                 "bỏ tin cậy thiết bị đều được ghi nhật ký.")

    # ---- Phụ lục D
    t = doc.table("Thuật ngữ")
    r = doc.find_row(t, "Thiết bị FaceID")
    doc.add_row(t, ["Thiết bị tin cậy",
                    "Điện thoại đã đăng ký và vừa quét FaceID thành công, được đăng nhập chỉ bằng PassCode trong một số ngày "
                    "(mặc định 30); thao tác quan trọng phải nhập lại PassCode (mục 2.5)."], like=r, after=r)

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
