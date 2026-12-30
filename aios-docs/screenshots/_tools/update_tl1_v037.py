# -*- coding: utf-8 -*-
"""TL1 bản 0.37 (14/12/2026): giao diện gọn cho điện thoại (AI Workspace 6.12.14: ai-workspace PR #43, main 9ece793, Release
v6.12.14; ứng dụng EDU 6.12.14: ai-workspace-edu PR #4, main 81e59b9). Bản Web 6.12.14 chưa triển khai tại Tổ chức nào.
- Trang bìa; "Những điểm mới trong bản 0.37"; 2.7; 2.8 (tên tệp tải về 6.12.14); 3.3; 3.4 (viết lại, ảnh màn hình mới);
  9.1; 12.1; Phụ lục C.
Ảnh: tl1_23_compact_ui.png (ba khung điện thoại 390x844: AI, Tra cứu - Kho Dữ liệu, Tôi), chụp từ AI Workspace main 9ece793 với
AI Gateway giả lập mock_docs.py.
(Bản 0.37 cũ ở nhánh docs/agent-gateway, PR #13, đã đóng, không hợp nhất: số bản 0.37 dùng lại cho nội dung này.)
Đầu vào: TL1 bản 0.36 ĐÃ điền mục lục. Đầu ra: bản 0.37 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v037.py <TL1_v036.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import insert_picture, new_section, renumber_shots, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE = "14/12/2026"
SHOT = lambda n: os.path.join(HERE, "..", n)  # noqa: E731
LBL = "[[ĐANG PHÁT TRIỂN]]"
CAP = "Ảnh màn hình 9. "     # chú thích mẫu: ảnh Trang Kho Dữ liệu (mục 3.3)
HIDDEN = ("Quản trị Định danh, Quản trị Phân vùng Kho Tri thức, Giám sát Hệ thống, Tích hợp MCP, Lưu trữ nhóm; ứng dụng EDU: "
          "thêm Trợ lý AI lập trình")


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


def shot_width(doc, caption_needle):
    pic = doc.find(caption_needle, "p").getprevious()
    return int(next(pic.iter(qn("wp:extent"))).get("cx")) / 360000


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.37, bản dự thảo ngày {DATE} (cập nhật bản 0.36: giao diện gọn cho điện thoại)")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1,
                 "AI Workspace nhánh main ngày 11/12/2026 (giao diện mới, bản Web chưa triển khai); ứng dụng Windows, Linux, "
                 "Android 6.12.11 đang thử nghiệm, chưa phát hành (ứng dụng 6.12.9 đang phát hành dùng giao diện của bản 0.34; "
                 "đã gồm Bản Giáo dục, xem TL3);",
                 f"AI Workspace nhánh main ngày {DATE}; ứng dụng Windows, Linux, Android 6.12.14 (giao diện gọn cho điện "
                 f"thoại) phát hành ngày {DATE}, bản Web 6.12.14 chưa triển khai; ứng dụng iThunder AI Workspace EDU 6.12.14 "
                 "cho Bản Giáo dục (xem TL3);")

    new_section(doc, "Những điểm mới trong bản 0.36", "Những điểm mới trong bản 0.37",
                f"So với bản 0.36, AI Workspace có giao diện gọn cho điện thoại {LBL}: có trong ứng dụng 6.12.14 (phát hành "
                f"ngày {DATE}) và trong bản Web khi Tổ chức cập nhật. Máy tính, máy tính bảng giữ giao diện như cũ:",
                "So với bản 0.35, trang Kho Dữ liệu có thêm Metadata",
                "Metadata của tệp: xem, thêm, sửa theo mẫu",
                [("Điện thoại: thanh tab dưới cùng AI, Trao đổi, Tra cứu, Lớp học (Bản Giáo dục), Tôi", "3.4"),
                 ("Kho Dữ liệu chỉ đọc trên điện thoại; các trang quản trị dùng trên máy tính, máy tính bảng", "3.3, 3.4, "
                  "Phụ lục C"),
                 ("Nút Đăng xuất và ô Giao diện gọn ở tab Tôi (Hồ sơ cá nhân)", "2.7, 9.1"),
                 ("Tên tệp tải về theo bản 6.12.14", "2.8")])

    # ---- 2.7
    p = para_with(doc, "Bấm Đăng xuất ở đầu thanh bên trái, cạnh họ tên của bạn")
    doc.replace_in(p, "Hãy luôn đăng xuất khi dùng máy tính chung.",
                   "Trên điện thoại (giao diện gọn, mục 3.4): chạm tab Tôi ở thanh dưới cùng, nút Đăng xuất ở đầu trang. Hãy "
                   "luôn đăng xuất khi dùng máy tính chung.")

    # ---- 2.8: tên tệp tải về
    n = 0
    for el in doc.body.iter(qn("w:t")):
        if el.text and "iThunder-AI-Workspace-6.12.9-" in el.text:
            el.text = el.text.replace("iThunder-AI-Workspace-6.12.9-", "iThunder-AI-Workspace-6.12.14-")
            n += 1
    assert n >= 6, n
    doc.changes.append(f"2.8: tên tệp 6.12.9 -> 6.12.14 ({n} chỗ)")

    # ---- 3.3
    p = para_with(doc, "Bên phải: trình xem tệp đang chọn, với nút RAG, tải về, xóa và đóng.")
    doc.replace_in(p, "Trên điện thoại, trình xem thay chỗ danh sách; bấm nút đóng để quay lại danh sách.",
                   "Trên điện thoại, trình xem thay chỗ danh sách; bấm nút đóng để quay lại danh sách. Từ 6.12.14, trên điện "
                   "thoại trang này chỉ để tra cứu: không có Tải lên, Đồng bộ Kho Tri thức, RAG, xóa, Cài đặt Kho (mục 3.4).")

    # ---- 3.4
    p = para_with(doc, "Trên điện thoại, dùng ứng dụng AI Workspace cho Android (mục 2.8)")
    doc.set_para(p, f"Trên điện thoại, dùng ứng dụng AI Workspace cho Android (mục 2.8) [[ĐÃ CÓ]]. Bản Web trên trình duyệt "
                    "điện thoại đóng lại như trên máy tính (mục 2.4). Ứng dụng cho iPhone, iPad là [[ĐỊNH HƯỚNG]].")
    width = shot_width(doc, CAP)
    bullet = para_with(doc, "Xem: bấm tên tệp hoặc biểu tượng con mắt.")
    x = doc.para_after(p, p,
                       f"**Giao diện gọn** {LBL}. Từ 6.12.14, trên điện thoại (màn hình hẹp), AI Workspace dành cho tra cứu và "
                       "làm việc với AI Cá nhân, Nhóm. Quyền của bạn không đổi: chỉ cách hiển thị gọn lại, AI Platform vẫn kiểm "
                       "tra quyền như trước.")
    for m in ["**Thanh tab dưới cùng**: **AI** (khung AI Chat/Work), **Trao đổi** (Trao đổi trực tuyến, chương 8), **Tra cứu** "
              "(Lịch sử Làm việc và trang Kho Dữ liệu, chuyển bằng hai nút ở đầu trang), **Lớp học** (chỉ khi Tổ chức bật "
              "Bản Giáo dục, xem TL3) và **Tôi** (Hồ sơ cá nhân, Giao diện, Đăng xuất).",
              "**Khung AI**: thanh bên trái ẩn để nhường chỗ cho khung trò chuyện; chạm biểu tượng menu để mở (chọn Kho, mở "
              "phân vùng), chạm vùng nền mờ để đóng. Ô nhập không có nút đính kèm tệp; lệnh nhanh chỉ còn /menu, /history, "
              "/thread, /data, /comm.",
              "**Kho Dữ liệu chỉ đọc**: chọn Kho, xem thư mục, tệp, tìm theo metadata; tải lên, xóa tệp, RAG, Đồng bộ Kho Tri "
              "thức làm trên máy tính hoặc máy tính bảng.",
              f"**Trang quản trị**: {HIDDEN}. Mở các trang này (ví dụ bằng liên kết) trên điện thoại chỉ thấy lời nhắc dùng "
              "máy tính hoặc máy tính bảng và nút Về AI Workspace.",
              "**Máy tính bảng, máy tính** giữ giao diện đầy đủ; Quản trị viên, Quản lý dùng mọi chức năng quản trị như trước. "
              "Muốn dùng giao diện gọn trên máy tính bảng: bật ô **Giao diện gọn** ở tab Hồ sơ của tôi (mục 9.1); lựa chọn "
              "được ghi nhớ trên máy đó.",
              "**iPhone, iPad** (khi có ứng dụng): tiêu đề trang nằm dưới thanh trạng thái, không bị che."]:
        x = doc.para_after(x, bullet, m)
    insert_picture(doc, x, SHOT("tl1_23_compact_ui.png"),
                   "Giao diện gọn trên điện thoại: khung AI, Tra cứu - Kho Dữ liệu (chỉ đọc) và tab Tôi (dữ liệu mẫu)",
                   width * 0.85, CAP)

    # ---- 9.1
    p = para_with(doc, "Bấm Hồ sơ cá nhân ở thanh bên trái (người có quyền quản trị định danh")
    doc.para_after(p, p, f"Trên điện thoại (giao diện gọn) {LBL}: chạm tab **Tôi**. Đầu trang là phần **Giao diện** với nút "
                         "**Đăng xuất**, sau đó là hồ sơ của bạn; các tab quản trị không hiện. Trên máy tính, máy tính bảng, "
                         "phần Giao diện nằm cuối tab Hồ sơ của tôi, có ô **Giao diện gọn** để dùng giao diện của điện thoại "
                         "(mục 3.4).")

    # ---- 12.1
    t = doc.table("Tôi không nhận được PassCode?")
    r = doc.find_row(t, "Không cài được bản mới đè lên bản cũ trên Android?")
    r = doc.add_row(t, ["Trên điện thoại không thấy Quản trị Định danh, Kho Tri thức, nút Tải lên?",
                        "Từ 6.12.14, điện thoại dùng giao diện gọn: các chức năng quản trị và tải lên, xóa, RAG làm trên máy "
                        "tính hoặc máy tính bảng. Quyền của bạn không đổi (mục 3.4)."], like=r, after=r)
    doc.add_row(t, ["Máy tính bảng hiện thanh tab dưới cùng, thiếu chức năng?",
                    "Ô Giao diện gọn đang bật trên máy đó: tắt ở tab Hồ sơ của tôi (mục 9.1)."], like=r, after=r)

    # ---- Phụ lục C
    p = para_with(doc, "Mẫu metadata  ĐANG PHÁT TRIỂN . Khi AI Platform đã có Metadata, Quản trị viên")
    doc.para_after(p, p, f"**Quản trị trên điện thoại** {LBL}. Từ 6.12.14, điện thoại dùng giao diện gọn (mục 3.4): các trang "
                         "Quản trị Định danh, Kho Tri thức, Giám sát Hệ thống, Tích hợp MCP, Lưu trữ nhóm chỉ dùng trên máy "
                         "tính hoặc máy tính bảng. Đây chỉ là giao diện; AI Platform vẫn kiểm tra quyền ở từng yêu cầu.")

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
