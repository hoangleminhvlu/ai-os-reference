# -*- coding: utf-8 -*-
"""TL1 bản 0.36 (11/12/2026): Metadata của Kho Dữ liệu (giao diện ai-workspace PR #38, có trong AI Workspace 6.12.11; AI
Platform iThunder-AI-OS PR #16, main ac2a7ae, CHƯA triển khai tại Tổ chức nào, nên phần Metadata đang ẩn).
- Trang bìa; "Những điểm mới trong bản 0.36"; mục mới 5.8 (ba ảnh màn hình); 3.3; 5.2; 5.5; 12.1; Phụ lục C.
Ảnh: tl1_20_metadata.png, tl1_21_metadata_edit.png, tl1_22_metadata_search.png, chụp từ AI Workspace main 75cbd41 với AI Gateway
giả lập (mock_docs.py dùng router, service Metadata thật của iThunder-AI-OS ac2a7ae trên Kho mẫu tạm, chỉ mục trong bộ nhớ).
Đầu vào: TL1 bản 0.35 ĐÃ điền mục lục. Đầu ra: bản 0.36 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v036.py <TL1_v035.docx> <thư mục ra>"""
import copy
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, clone_heading, insert_picture, new_section, renumber_shots, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE = "11/12/2026"
SHOT = lambda n: os.path.join(HERE, "..", n)  # noqa: E731
LBL = "[[ĐANG PHÁT TRIỂN]]"
CAP = "Ảnh màn hình 9. "     # chú thích mẫu: ảnh Trang Kho Dữ liệu (mục 3.3)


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
                 f"0.36, bản dự thảo ngày {DATE} (cập nhật bản 0.35: Metadata của Kho Dữ liệu)")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1,
                 "đã triển khai tại AI-TECH Center và các Tổ chức ngày 09/12/2026;",
                 "đã triển khai tại AI-TECH Center và các Tổ chức ngày 09/12/2026; Metadata của Kho Dữ liệu (AI Platform "
                 f"nhánh main ngày {DATE}) chưa triển khai;")

    new_section(doc, "Những điểm mới trong bản 0.35", "Những điểm mới trong bản 0.36",
                f"So với bản 0.35, trang Kho Dữ liệu có thêm Metadata {LBL}: giao diện có sẵn trong ứng dụng 6.12.11, nhưng "
                "chỉ hiện khi AI Platform của Tổ chức được cập nhật. Hiện chưa Tổ chức nào cập nhật, nên bạn chưa thấy các "
                "nút này:",
                "So với bản 0.34, giao diện AI Workspace được sắp xếp lại",
                "Thanh bên phải tạm ẩn, khung AI Chat/Work rộng hơn",
                [("Metadata của tệp: xem, thêm, sửa theo mẫu (Chung, Công văn, Chứng từ, Hình ảnh, Âm thanh / Video), thêm "
                  "trường tự do, xuất Dublin Core; tìm theo metadata trong mọi Kho", "5.8"),
                 ("Kho Dữ liệu lưu được cả ảnh, âm thanh, video, tệp Office, tệp nén; chỉ PDF, Word, văn bản, Markdown được "
                  "RAG", "3.3, 5.2, 5.8"),
                 ("Mẫu metadata của Kho trong trang Kho Tri thức; Quản trị viên quản lý mẫu của Tổ chức", "5.5, Phụ lục C")])

    # ---- 3.3
    p = para_with(doc, "Bên trái: danh sách theo từng thư mục.")
    doc.set_para(p, "Bên trái: danh sách theo từng thư mục. Đường dẫn ở đầu (bấm một cấp để quay lên), ô lọc, các thư mục "
                    "con, rồi các tệp với nút xem, RAG, gỡ đoạn tri thức, xóa (mục 5.7). Cuối danh sách là mục **Chỉ còn trong "
                    "Kho Tri thức**: các tệp AI vẫn dùng được nhưng không còn trong Kho Dữ liệu (đã xóa, chuyển chỗ, hoặc nạp "
                    "trực tiếp từ khung Chat, Trao đổi trực tuyến). Khi AI Platform của Tổ chức đã có Metadata "
                    f"{LBL}: thêm ô **Tìm theo metadata** và nút thẻ ở từng tệp (mục 5.8).")

    # ---- 5.2
    t = doc.table("Đính kèm bằng nút kẹp giấy")
    cell_replace(doc, t, "Định dạng", 1, "PDF, Word (.docx), văn bản (.txt), Markdown (.md)",
                 "PDF, Word (.docx), văn bản (.txt), Markdown (.md). Khi AI Platform của Tổ chức đã có Metadata: lưu được cả "
                 "ảnh, âm thanh, video, tệp Office, tệp nén để xem, tải về và mô tả bằng metadata, nhưng chỉ bốn định dạng "
                 "trên được RAG (mục 5.8)")

    # ---- 5.5
    p = para_with(doc, "Gõ lệnh /knowledge trong ô nhập để mở trang Quản trị Phân vùng Kho Tri thức.")
    doc.para_after(p, p, f"{LBL} Khi AI Platform đã có Metadata, trang này có thêm khung **Metadata cho Kho Dữ liệu**: cho "
                         "biết mẫu metadata mặc định của Kho; người có quyền Quản trị Kho bấm **Lập lại chỉ mục metadata** khi "
                         "tìm theo metadata thiếu kết quả. Quản trị viên (và Quản lý, với các Kho mình quản trị) thêm, sửa mẫu "
                         "và chọn Kho dùng mẫu (Phụ lục C).")

    # ---- 5.8 (trước tiêu đề 6)
    width = shot_width(doc, CAP)
    tpl = para_with(doc, "Kho Dữ liệu có thể rất lớn, nhất là Kho Cá nhân")
    bullet = para_with(doc, "Xem: bấm tên tệp hoặc biểu tượng con mắt.")
    step = para_with(doc, "giữ dấu chọn Tự động RAG tệp văn bản khi tải lên")
    anchor = doc.heading("6. Làm việc theo dự án và nhóm").getprevious()
    h = clone_heading(doc, "5.7. Kho Dữ liệu lớn: duyệt theo thư mục và RAG theo yêu cầu", anchor, "5.8. Metadata của tệp")
    x = doc.para_after(h, tpl,
                       f"{LBL} Metadata là phần mô tả một tệp: tiêu đề, tác giả, ngày, số hiệu công văn, nơi chụp ảnh... "
                       "Metadata giúp bạn tìm lại tệp theo nội dung mô tả, kể cả ảnh, bản ghi âm, video mà AI không đọc được. "
                       "Phần này chỉ hiện khi AI Platform của Tổ chức đã cập nhật chức năng Metadata (ứng dụng từ 6.12.11, hoặc "
                       "bản Web đã cập nhật); hiện chưa Tổ chức nào cập nhật.")
    for m in ["**Nhận biết**: ở trang Kho Dữ liệu, tệp đã có metadata có biểu tượng thẻ màu xanh và tiêu đề metadata ngay dưới "
              "tên tệp. Ảnh, âm thanh, video, tệp Office ghi **Lưu trữ**: được lưu, xem hoặc tải về và có metadata, nhưng "
              "không RAG được.",
              "**Xem**: bấm biểu tượng thẻ cạnh tệp. Khung Metadata mở phía trên nội dung tệp, gồm các trường theo mẫu và "
              "**Thông tin kỹ thuật** do hệ thống tự ghi (kiểu tệp, dung lượng, số trang, kích thước ảnh, thời lượng, mã "
              "SHA-256). PDF, ảnh, âm thanh, video xem ngay trong trang; tệp Office, tệp nén chỉ tải về."]:
        x = doc.para_after(x, bullet, m)
    cap = insert_picture(doc, x, SHOT("tl1_20_metadata.png"),
                         "Metadata của một ảnh (mẫu Hình ảnh): các trường mô tả, thông tin kỹ thuật và ảnh bên dưới (dữ liệu "
                         "mẫu)", width, CAP)
    x = doc.para_after(cap, tpl, "Thêm hoặc sửa metadata (cần quyền Quản trị Kho):")
    for n, m in enumerate([
            "Bấm biểu tượng thẻ cạnh tệp, rồi bấm **Thêm metadata** (tệp đã có metadata: bấm **Sửa**).",
            "Chọn **Mẫu metadata**. Mỗi Kho có mẫu mặc định: Chung (Dublin Core) cho tài liệu, Hình ảnh cho ảnh, Âm thanh / "
            "Video cho bản ghi; Tổ chức có thể có mẫu riêng như Công văn đến, Công văn đi, Chứng từ.",
            "Điền các trường; trường có dấu * là bắt buộc. Với chủ đề, thẻ, gõ các từ cách nhau bằng dấu phẩy. Cần ghi thêm "
            "thông tin ngoài mẫu: bấm **Thêm trường tự do**.",
            "Bấm **Lưu**. Tiêu đề metadata hiện ngay dưới tên tệp."], start=1):
        x = doc.step_after(x, step, n, m)
    cap = insert_picture(doc, x, SHOT("tl1_21_metadata_edit.png"),
                         "Thêm metadata cho biên bản họp theo mẫu Chung (Dublin Core) (dữ liệu mẫu)", width, CAP)
    x = cap
    for m in ["**Tìm**: gõ vào ô **Tìm theo metadata trong mọi Kho** ở đầu danh sách rồi bấm Enter. Hệ thống tìm trong mọi "
              "trường, không phân biệt dấu tiếng Việt, trên mọi Kho bạn được đọc. Bấm một kết quả thuộc Kho đang chọn để mở "
              "tệp; kết quả ở Kho khác: chọn Kho đó trước. Bấm dấu X hoặc xóa ô tìm để quay lại thư mục.",
              "**Xuất**: bấm **Dublin Core** để tải metadata dạng XML theo chuẩn Dublin Core, dùng khi chuyển hồ sơ sang phần "
              "mềm lưu trữ khác.",
              "**Xóa metadata**: bấm biểu tượng thùng rác trong khung Metadata. Xóa tệp thì metadata đi cùng tệp vào thùng rác "
              "của Kho."]:
        x = doc.para_after(x, bullet, m)
    cap = insert_picture(doc, x, SHOT("tl1_22_metadata_search.png"),
                         "Tìm theo metadata: gõ khai giang, kết quả ở Kho Cá nhân và Kho Công khai (dữ liệu mẫu)", width * 0.5,
                         CAP)
    gap = copy.deepcopy(blank_para(doc))
    cap.addnext(gap)
    doc.note_after(gap, "Lưu ý",
                   "Quyền theo Kho: người có quyền Chỉ khai thác xem, tìm và xuất được metadata; chỉ người có quyền Quản trị "
                   "Kho mới thêm, sửa, xóa. Metadata nằm cạnh tệp trong Kho nên đi theo tệp khi sao chép, sao lưu; metadata "
                   "trong Kho Cá nhân đi theo bạn qua mọi Tổ chức. Sửa metadata ở Kho của Tổ chức và phân vùng được ghi nhật ký.",
                   blank_template=blank_para(doc))

    # ---- 12.1
    t = doc.table("Tôi không nhận được PassCode?")
    r = doc.find_row(t, "Tôi xóa nhầm tệp?")
    r = doc.add_row(t, ["Không thấy nút Metadata (biểu tượng thẻ) ở trang Kho Dữ liệu?",
                        "AI Platform của Tổ chức chưa cập nhật chức năng Metadata. Khi Tổ chức cập nhật, ứng dụng từ 6.12.11 "
                        "tự hiện, không cần cài lại (mục 5.8)."], like=r, after=r)
    doc.add_row(t, ["Vì sao ảnh, video trong Kho ghi Lưu trữ, không RAG được?",
                    "AI chỉ đọc được PDF, Word, văn bản, Markdown. Ảnh, âm thanh, video, tệp Office khác được lưu và mô tả "
                    "bằng metadata để tìm lại (mục 5.8)."], like=r, after=r)

    # ---- Phụ lục C
    p = para_with(doc, "Mở lại bản Web cho Tổ chức")
    doc.para_after(p, p, f"**Mẫu metadata** {LBL}. Khi AI Platform đã có Metadata, Quản trị viên mở trang Kho Tri thức "
                         "(/knowledge), chọn Kho, rồi ở khung **Metadata cho Kho Dữ liệu** bấm **Thêm mẫu** hoặc **Sửa** một "
                         "mẫu: đặt tên, thêm trường (nhãn, kiểu: văn bản, đoạn văn, ngày, số, danh sách chọn, thẻ; bắt buộc "
                         "hay không; ánh xạ Dublin Core) và các Kho dùng mẫu làm mặc định. Mẫu dựng sẵn sửa được và trả về "
                         "được như ban đầu. Quản lý chỉ quản lý mẫu gắn với các Kho mình có quyền quản trị (mục 5.5, 5.8).")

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
