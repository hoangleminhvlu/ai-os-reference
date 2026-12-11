# -*- coding: utf-8 -*-
"""TL1 bản 0.35 (11/12/2026): giao diện mới của AI Workspace (ai-workspace PR #40, hợp nhất 11/12/2026; ứng dụng 6.12.11,
PR #41, đang thử nghiệm, chưa phát hành): thông tin người dùng và nút Đăng xuất ở đầu thanh bên trái, mục Định danh chỉ còn một
mục, Kho Dữ liệu thành trang đầy đủ (/data), thanh bên phải tạm ẩn.
- Trang bìa; "Những điểm mới trong bản 0.35"; 2.7; 3 (Hình 2, Ảnh màn hình 8); 3.1; 3.2; 3.3 (Trang Kho Dữ liệu, ảnh mới);
  3.4; 4.4 (/menu, /data); 4.7 (ảnh khung mã); 5.2; 5.4; 5.5; 5.7; 6 (ảnh Mở Kho); 9.1.
Ảnh: tl1_00_zones.png (draw_zones_v035.py), tl1_03_workspace.png, tl1_07_answer.png, tl1_16_code_block.png, tl1_04_public.png,
tl1_19_data_store.png, chụp từ AI Workspace main 75cbd41 với AI Gateway giả lập (mock_docs.py).
Đầu vào: TL1 bản 0.34 ĐÃ điền mục lục. Đầu ra: bản 0.35 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v035.py <TL1_v034.docx> <thư mục ra>"""
import os
import sys

from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import insert_picture, new_section, renumber_shots, set_caption, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE, VER, OLD = "11/12/2026", "6.12.11", "6.12.9"
SHOT = lambda n: os.path.join(HERE, "..", n)  # noqa: E731
LBL = "[[ĐANG PHÁT TRIỂN]]"


def para_with(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def replace_picture_fit(doc, caption_needle, path, title=None):
    """Thay ảnh trước chú thích, giữ bề rộng, đổi chiều cao theo tỷ lệ ảnh mới; title: chú thích mới."""
    cap = doc.find(caption_needle, "p")
    pic = cap.getprevious()
    blip = pic.find(".//" + qn("a:blip"))
    part = doc.d.part.related_parts[blip.get(qn("r:embed"))]
    with open(path, "rb") as f:
        part._blob = f.read()
    w, h = Image.open(path).size
    for tag in ("wp:extent", "a:ext"):
        for ext in pic.iter(qn(tag)):
            ext.set("cy", str(int(int(ext.get("cx")) * h / w)))
    if title:
        set_caption(doc, cap, title)
    doc.changes.append(f"Thay ảnh: {caption_needle}")
    return cap, int(next(pic.iter(qn("wp:extent"))).get("cx")) / 360000


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.35, bản dự thảo ngày {DATE} (cập nhật bản 0.34: giao diện mới, trang Kho Dữ liệu)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 "AI Platform nhánh main ngày 09/12/2026, đã triển khai tại AI-TECH Center và các Tổ chức ngày 09/12/2026; "
                 f"AI Workspace nhánh main ngày {DATE} (giao diện mới, bản Web chưa triển khai); ứng dụng Windows, Linux, "
                 f"Android {VER} đang thử nghiệm, chưa phát hành (ứng dụng {OLD} đang phát hành dùng giao diện của bản 0.34; "
                 "đã gồm Bản Giáo dục, xem TL3); ứng dụng iOS, iPadOS, macOS đang build thử, chưa phát hành")

    new_section(doc, "Những điểm mới trong bản 0.34", "Những điểm mới trong bản 0.35",
                f"So với bản 0.34, giao diện AI Workspace được sắp xếp lại {LBL}: có trong ứng dụng {VER} (đang thử nghiệm, "
                f"chưa phát hành) và trong bản Web khi Tổ chức cập nhật. Ứng dụng {OLD} vẫn có thanh bên phải như bản 0.34; "
                "các thao tác với tệp và RAG không đổi:",
                "So với bản 0.33, AI Workspace có thêm ứng dụng cho máy tính Linux",
                "Ứng dụng cho máy tính Linux: gói .deb và AppImage, bản thử nghiệm",
                [("Họ tên, vai trò và nút Đăng xuất ở đầu thanh bên trái, ngay dưới Logo (trên điện thoại luôn thấy được); mục "
                  "Định danh chỉ còn một mục: Quản trị Định danh hoặc Hồ sơ cá nhân", "2.7, 3.1, 3.4, 9.1"),
                 ("Trang Kho Dữ liệu đầy đủ: mở bằng nút Kho Dữ liệu ở thanh bên trái, Mở Kho Dữ liệu trên thẻ thông tin Kho "
                  "hoặc lệnh /data; danh sách thư mục, tệp và trình xem tệp trên cùng một trang", "3.3, 4.4, 5.2, 5.4, 5.7"),
                 ("Thanh bên phải tạm ẩn, khung AI Chat/Work rộng hơn; Logo gọn hơn", "3, 3.2")])

    # ---- 2.7
    p = para_with(doc, "ở cuối thanh bên trái. Hãy luôn đăng xuất")
    doc.set_para(p, f"Bấm **Đăng xuất** ở đầu thanh bên trái, cạnh họ tên của bạn, ngay dưới Logo (ứng dụng {OLD}: cuối "
                    "thanh bên trái). Hãy luôn đăng xuất khi dùng máy tính chung.")

    # ---- 3
    p = para_with(doc, "Màn hình làm việc chính gồm ba vùng")
    doc.set_para(p, "Màn hình làm việc chính gồm hai vùng: thanh bên trái và khung AI Chat/Work. Thanh bên phải tạm ẩn để "
                    "sau này hiển thị thông tin khác; Kho Dữ liệu mở thành trang riêng (mục 3.3).")
    replace_picture_fit(doc, "Hình 2. Sơ đồ ba vùng", SHOT("tl1_00_zones.png"), "Sơ đồ hai vùng của màn hình AI Workspace")
    _, width = replace_picture_fit(doc, "Ảnh màn hình 8. ", SHOT("tl1_03_workspace.png"),
                                   "AI Workspace: thanh bên trái (họ tên, vai trò, Đăng xuất ngay dưới Logo) và khung AI "
                                   "Chat/Work; thanh bên phải đã ẩn (dữ liệu mẫu)")

    # ---- 3.1
    t = doc.table("Tên AI Workspace và logo")
    doc.set_cell(t, doc.find_row(t, "Tên AI Workspace và logo"), 1,
                 "Tên AI Workspace và logo. Rê chuột lên dòng tên để xem Tổ chức đang dùng. Ngay dưới logo: họ tên kèm Mã ID, "
                 "nhãn vai trò có màu riêng, nút **Đăng xuất**.", code=False)
    doc.set_cell(t, doc.find_row(t, "Kho Cá nhân của bạn; danh sách Kho Tổ chức"), 1,
                 "Kho Cá nhân của bạn; danh sách Kho Tổ chức và Dự án để chọn kho khác, kèm mô tả kho; nút **Kho Dữ liệu** mở "
                 "trang Kho Dữ liệu của kho đang chọn (mục 3.3); nút Mở phân vùng Public... (Quản trị viên: Mở Kho phân vùng...).", code=False)
    doc.set_cell(t, doc.find_row(t, "Hồ sơ cá nhân. Người có quyền quản trị"), 1,
                 "Một mục: **Quản trị Định danh** nếu bạn có quyền quản trị định danh (Quản trị viên, Quản lý được cấp quyền; "
                 "hồ sơ của bạn ở tab Hồ sơ của tôi), hoặc **Hồ sơ cá nhân**.", code=False)
    r = doc.find_row(t, "Họ tên kèm Mã ID, nhãn vai trò")
    doc.set_cell(t, r, 1, "Ứng dụng Windows, Linux: nút **Cỡ chữ**, **Cỡ hiển thị** (mục 2.8). Bản Web, Android: không có.", code=False)

    # ---- 3.2
    p = para_with(doc, "Khi bạn mở một tệp, khu vực này chuyển thành trình xem tệp")
    doc.replace_in(p, "Khi bạn mở một tệp, khu vực này chuyển thành trình xem tệp; bấm nút đóng để quay lại hội thoại.",
                   "Thẻ thông tin Kho có liên kết Mở Kho Dữ liệu (mục 3.3) và Chọn Kho Tri thức khác.")

    # ---- 3.3
    h = doc.heading("3.3. Thanh bên phải")
    doc.replace_in(h, "Thanh bên phải", "Trang Kho Dữ liệu")
    b1 = para_with(doc, "Thông số phân vùng: số tệp, số đoạn, dung lượng")
    doc.set_para(b1, "Mở trang: bấm **Kho Dữ liệu** ở thanh bên trái, **Mở Kho Dữ liệu** trên thẻ thông tin Kho, hoặc gõ "
                     f"**/data**. Nút mũi tên ở đầu trang đưa bạn về AI Chat/Work với kho đang xem. {LBL} Ứng dụng {OLD} và "
                     "bản Web chưa cập nhật: các mục dưới đây nằm ở thanh bên phải.")
    b2 = para_with(doc, "Kho Dữ liệu: xem theo từng thư mục. Đường dẫn ở đầu danh sách")
    doc.set_para(b2, "Đầu trang: danh sách chọn Kho; nút **Làm mới**, **Tải lên**, **Đồng bộ Kho Tri thức** (khi đang xem một "
                     "thư mục: **RAG thư mục đang xem**) và **Cài đặt Kho** (trang Kho Tri thức, mục 5.5); Mã định danh vùng, "
                     "số tệp, số đoạn, dung lượng và Quyền của bạn (Quản trị hoặc Chỉ khai thác); dấu chọn Tự động RAG khi tải "
                     "lên và RAG lại cả tệp đã đồng bộ.")
    b3 = para_with(doc, "Chỉ còn trong Kho Tri thức: các tệp AI vẫn dùng được nhưng không còn")
    doc.set_para(b3, "Bên trái: danh sách theo từng thư mục. Đường dẫn ở đầu (bấm một cấp để quay lên), ô lọc, các thư mục "
                     "con, rồi các tệp với nút xem, RAG, gỡ đoạn tri thức, xóa (mục 5.7). Cuối danh sách là mục **Chỉ còn trong "
                     "Kho Tri thức**: các tệp AI vẫn dùng được nhưng không còn trong Kho Dữ liệu (đã xóa, chuyển chỗ, hoặc nạp "
                     "trực tiếp từ khung Chat, Trao đổi trực tuyến).")
    b4 = para_with(doc, "Đồng bộ Kho Tri thức (khi đang xem một thư mục: RAG thư mục đang xem): nạp")
    doc.set_para(b4, "Bên phải: trình xem tệp đang chọn, với nút RAG, tải về, xóa và đóng. Trên điện thoại, trình xem thay chỗ "
                     "danh sách; bấm nút đóng để quay lại danh sách.")
    insert_picture(doc, b4, SHOT("tl1_19_data_store.png"),
                   "Trang Kho Dữ liệu: Kho Cá nhân, thư mục và tệp bên trái, trình xem tệp bên phải (dữ liệu mẫu)",
                   width, "Ảnh màn hình 8. ")

    # ---- 3.4
    p = para_with(doc, "Hai thanh bên được ẩn để nhường chỗ cho khung trò chuyện")
    doc.replace_in(p, "Hai thanh bên được ẩn để nhường chỗ cho khung trò chuyện. Chạm biểu tượng menu để mở thanh bên, chạm "
                      "vùng nền mờ để đóng.",
                   "Thanh bên trái được ẩn để nhường chỗ cho khung trò chuyện. Chạm biểu tượng menu để mở, chạm vùng nền mờ "
                   "để đóng; họ tên và nút Đăng xuất ở ngay đầu thanh nên luôn thấy được.")

    # ---- 4.4
    t = doc.table("Hiện danh sách lệnh, mở cả hai thanh bên.")
    doc.set_cell(t, doc.find_row(t, "Hiện danh sách lệnh, mở cả hai thanh bên."), 1, "Hiện danh sách lệnh, mở thanh bên trái.")
    r = doc.find_row(t, "Mở trang quản lý Kho Tri thức.")
    doc.add_row(t, ["/data", "Mở trang Kho Dữ liệu của kho đang chọn (mục 3.3)."], like=r, after=r, note="4.4: lệnh /data")

    # ---- 4.7, 6: ảnh có thanh bên phải cũ
    replace_picture_fit(doc, "Ảnh màn hình 10. ", SHOT("tl1_07_answer.png"))
    replace_picture_fit(doc, "Ảnh màn hình 11. ", SHOT("tl1_16_code_block.png"))
    replace_picture_fit(doc, "Ảnh màn hình 12. ", SHOT("tl1_04_public.png"))

    # ---- 5.2
    p = para_with(doc, "Ở mục Kho Dữ liệu bên phải, giữ dấu chọn")
    doc.replace_in(p, "Ở mục ", "Mở trang ")
    doc.replace_in(p, " bên phải, giữ dấu chọn ", " (nút Kho Dữ liệu ở thanh bên trái, mục 3.3), giữ dấu chọn ")
    doc.replace_in(p, "Tự động RAG vào Kho Tri thức khi tải lên", "Tự động RAG tệp văn bản khi tải lên")
    p = para_with(doc, "Bấm biểu tượng tải lên, chọn một hoặc nhiều tệp.")
    doc.replace_in(p, "Bấm biểu tượng ", "Bấm nút ")
    doc.replace_in(p, ", chọn một hoặc nhiều tệp.", ", chọn một hoặc nhiều tệp; tệp được đặt vào thư mục đang xem.")

    # ---- 5.4
    p = para_with(doc, "Tệp mở ngay ở khung giữa.")
    doc.replace_in(p, "Tệp mở ngay ở khung giữa.", "Tệp mở ở bên phải trang Kho Dữ liệu.")
    p = para_with(doc, "ở cuối thanh bên phải để nạp các tệp mới")
    doc.replace_in(p, "ở cuối thanh bên phải", "ở đầu trang Kho Dữ liệu")

    # ---- 5.5
    p = para_with(doc, "Muốn loại bỏ hẳn, hãy xóa tệp ở mục Kho Dữ liệu.")
    doc.replace_in(p, "hãy xóa tệp ở mục Kho Dữ liệu.", "hãy xóa tệp ở trang Kho Dữ liệu.")

    # ---- 5.7
    p = para_with(doc, "nút cuối thanh bên phải đổi thành")
    doc.replace_in(p, "nút cuối thanh bên phải đổi thành", "nút Đồng bộ Kho Tri thức ở đầu trang Kho Dữ liệu đổi thành")
    p = para_with(doc, "Theo dõi tiến trình và kết quả trong khung Chat.")
    doc.replace_in(p, "Theo dõi tiến trình và kết quả trong khung Chat.",
                   "Kết quả hiện ở đầu trang Kho Dữ liệu (lệnh /rag-sync: trong khung Chat).")

    # ---- 9.1
    p = para_with(doc, "Bấm Hồ sơ cá nhân ở thanh bên trái:")
    doc.set_para(p, "Bấm **Hồ sơ cá nhân** ở thanh bên trái (người có quyền quản trị định danh: bấm **Quản trị Định danh**, tab "
                    "**Hồ sơ của tôi**):")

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
