# -*- coding: utf-8 -*-
"""TL2 bản 0.34 (11/12/2026): Metadata cho Kho Dữ liệu (iThunder-AI-OS PR #16, main ac2a7ae; giao diện ai-workspace PR #38,
có trong AI Workspace 6.12.11). Mã đã hợp nhất, đã có gói triển khai AI Platform ac2a7ae, CHƯA triển khai tại Tổ chức nào.
- Trang bìa; "Những điểm mới trong bản 0.34"; mục mới 7.8; 7.5, 7.6; 9.4 (hộp Lưu ý gói ac2a7ae); 10.1; 11.1 (lệnh, kết quả);
  Phụ lục A.2, B, C, G.
Đầu vào: TL2 bản 0.33 ĐÃ điền mục lục. Đầu ra: bản 0.34 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v034.py <TL2_v033.docx> <thư mục ra>"""
import copy
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, clone_heading, new_section, unfill_toc  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
DATE = "11/12/2026"
LBL = "[[ĐANG PHÁT TRIỂN]]"

SECTION = [
    f"{LBL} Kho Dữ liệu lưu mọi loại dữ liệu của Tổ chức và người dùng: văn bản thô hay đã số hóa, ảnh quét, ảnh, âm thanh, "
    "video, tệp Office, tệp nén (DATA_STORE_EXTENSIONS, 47 định dạng mặc định). Chỉ tệp PDF, DOCX, TXT, MD "
    "(DATA_FILE_EXTENSIONS) được xem nội dung văn bản và nạp vào Kho Tri thức; tệp khác được lưu, xem trực tiếp hoặc tải về "
    "và quản trị Metadata. Phân loại thô vẫn là các kho (mục 7.1); Metadata mô tả từng tệp theo mẫu. Mã ở data_meta/ "
    "(iThunder-AI-OS PR #16, main ac2a7ae), giao diện có trong AI Workspace 6.12.11 (ai-workspace PR #38); chưa triển khai "
    "tại Tổ chức nào, gói triển khai đã chuẩn bị (mục 9.4).",
]
BULLETS = [
    "Lưu ở đâu: metadata của <thư mục>/<tên> nằm ở <thư mục>/.metadata/<tên>.json, ngay cạnh tệp (thư mục ẩn nên danh "
    "sách tệp, xem tệp và RAG bỏ qua). Sao chép, sao lưu thư mục là mang theo metadata; Kho Cá nhân trên máy chủ dữ liệu "
    "của người dùng mang metadata theo người dùng qua mọi Tổ chức. Tệp JSON tự mô tả (lược đồ ithunder.data-metadata/1: "
    "mẫu, nhãn và kiểu từng trường, người sửa, thời điểm). Xóa tệp thì metadata vào .Trash cùng tệp.",
    "Thông tin kỹ thuật tự sinh: kích thước, MIME, SHA-256 (tệp tới 512 MB), số trang PDF (pypdf), kích thước ảnh "
    "(Pillow), thời lượng âm thanh, video bằng ffprobe (gói ffmpeg, tối đa 15 giây mỗi tệp; tắt bằng DATA_META_FFPROBE=false; "
    "máy không có ffprobe thì bỏ qua, Metadata vẫn chạy).",
    "Mẫu metadata: sáu mẫu dựng sẵn trong mã, rút từ phần mềm Kho Dữ liệu – Hồ sơ văn bản số hóa cũ: Chung (Dublin Core), "
    "Công văn đến, Công văn đi, Chứng từ, Hình ảnh, Âm thanh / Video. Kho chưa có mẫu riêng: ảnh dùng mẫu Hình ảnh, âm "
    "thanh và video dùng mẫu Âm thanh / Video, tệp khác dùng mẫu Chung. Kiểu trường: văn bản, đoạn văn, ngày, số, danh sách "
    "chọn, thẻ; trường có thể ánh xạ phần tử Dublin Core để xuất XML; người sửa thêm được trường tự do.",
    "Quản lý mẫu: vai trò trong DATA_META_TEMPLATE_ROLES (mặc định admin) thêm mẫu, ghi đè mẫu dựng sẵn cùng khóa (bảng "
    "iAIP_data_meta_templates) và chọn các Kho dùng mẫu làm mặc định. Vai trò trong DATA_META_SCOPED_TEMPLATE_ROLES (mặc "
    "định manager) chỉ quản lý mẫu gắn với các Kho mình có quyền quản trị (kho cấp Tổ chức, phân vùng mình tham gia), không "
    "ghi đè mẫu dựng sẵn, không tạo mẫu dùng chung toàn Tổ chức.",
    "Quyền: theo đúng quyền Kho (mục 7.1, 7.2). Quyền đọc: xem metadata và thông tin kỹ thuật, tìm, xuất Dublin Core XML; "
    "quyền quản trị (manage): sửa, xóa metadata, lập lại chỉ mục. Sửa metadata, mẫu ở kho cấp Tổ chức và phân vùng ghi nhật "
    "ký Định danh data.metadata.* (kèm giá trị cũ, mới); Kho Cá nhân do người dùng tự quản lý nên chỉ ghi nhật ký máy chủ.",
    "Tìm kiếm: bảng iAIP_data_metadata chỉ là chỉ mục, không phải nguồn gốc. Tìm không phân biệt dấu tiếng Việt trong mọi "
    "trường, trên các Kho người dùng được đọc (mặc định 50, tối đa 200 kết quả). Lỗi PostgreSQL không làm mất metadata: lập "
    "lại chỉ mục của một Kho từ các tệp .metadata/*.json (tối đa 200.000 tệp mỗi lần).",
    "Xem trực tiếp an toàn: /api/data/file/raw chỉ trả inline cho PDF, văn bản, ảnh raster, âm thanh, video (tua được nhờ "
    "Range); HTML, SVG, XML, Office, tệp nén luôn tải xuống dạng application/octet-stream kèm X-Content-Type-Options: "
    "nosniff, để tệp tải lên không chạy được mã kịch bản trên tên miền của AI Platform.",
]
AFTER = [
    "Giao diện AI Workspace 6.12.11: trang Kho Dữ liệu (/data) có nút Metadata ở từng tệp (đổi màu khi tệp đã có metadata), "
    "tiêu đề metadata hiện dưới tên tệp, ô tìm theo metadata trong mọi Kho được đọc; trình xem tệp có khung Metadata (xem, "
    "sửa theo mẫu, thêm trường tự do, xóa, xuất Dublin Core XML). Quản trị Kho Tri thức có khung Metadata của Kho: mọi người "
    "xem mẫu mặc định, người quản trị Kho lập lại chỉ mục, người quản lý mẫu thêm, sửa mẫu và chọn Kho dùng mẫu. Giao diện "
    "chỉ hiện khi /api/data/files trả metadata_enabled = true, nên với AI Platform c6a5060 đang chạy ở các Tổ chức, phần "
    "Metadata tự ẩn.",
    "Tắt cả chức năng bằng DATA_META_ENABLED=false. AI Gateway (nginx) không cần đổi vì chuyển nguyên /api/; tải lên tệp lớn "
    "như video cần client_max_body_size không nhỏ hơn DATA_UPLOAD_MAX_MB (50 MB). Kiểm thử tests/data_meta/test_data_meta.py "
    f"và tests/identity/test_22_data_metadata.py đạt ngày {DATE} (mục 11.1). Chưa thử trên máy chủ Tổ chức, với dữ liệu "
    "thật và trên ứng dụng máy trạm thật.",
]


def para(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def cell_replace(doc, t, needle, col, old, new):
    r = doc.find_row(t, needle)
    text = doc.text_of(t.cell(r, col)._tc)
    assert old in text, (needle, old)
    doc.set_cell(t, r, col, text.replace(old, new), code=False)


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.34, bản dự thảo ngày {DATE} (cập nhật bản 0.33: Metadata cho Kho Dữ liệu)")
    cell_replace(doc, t, "Phiên bản phần mềm đối chiếu", 1,
                 "Nhánh main iThunder-AI-OS ac2a7ae (Metadata Kho Dữ liệu, PR #16) chưa triển khai, chưa mô tả trong tài liệu này",
                 "Nhánh main iThunder-AI-OS ac2a7ae (Metadata cho Kho Dữ liệu, PR #16) mô tả ở mục 7.8, chưa triển khai; gói "
                 "triển khai đã chuẩn bị (mục 9.4)")

    new_section(doc, "Những điểm mới trong bản 0.33", "Những điểm mới trong bản 0.34",
                f"Metadata cho Kho Dữ liệu {LBL} (iThunder-AI-OS PR #16, main ac2a7ae; giao diện có sẵn trong AI Workspace "
                "6.12.11, ai-workspace PR #38). Mã đã hợp nhất, gói triển khai AI Platform đã chuẩn bị, chưa triển khai tại Tổ "
                "chức nào: các Tổ chức vẫn chạy c6a5060 nên giao diện Metadata tự ẩn:",
                "Giao diện AI Workspace 6.12.11 được sắp xếp lại",
                "Thông tin người dùng và Đăng xuất dưới Logo",
                [("Metadata từng tệp theo mẫu (Dublin Core, Công văn đến / đi, Chứng từ, Hình ảnh, Âm thanh / Video), lưu cạnh "
                  "tệp; chỉ mục tìm kiếm; quyền theo Kho; nhật ký", "7.8"),
                 ("Kho Dữ liệu lưu mọi loại tệp (ảnh, âm thanh, video, Office, tệp nén); chỉ PDF, DOCX, TXT, MD được RAG; xem "
                  "trực tiếp an toàn", "7.5, 7.8, 10.1"),
                 ("Khoảng cách tới Knowledge Object: metadata của tệp đã có, chưa đưa vào đoạn tri thức", "7.6"),
                 ("Gói triển khai AI Platform ac2a7ae; API /api/data/metadata; bảng iAIP_data_meta_templates, "
                  "iAIP_data_metadata; biến DATA_META_*, DATA_STORE_EXTENSIONS; kiểm thử", "9.4, 11.1, A.2, B, C")])

    # ---- 7.8 (trước tiêu đề 8)
    anchor = doc.heading("8. Các chức năng AI").getprevious()
    h = clone_heading(doc, "7.7. Kết nối Kho Dữ liệu với kho đám mây", anchor, "7.8. Metadata cho Kho Dữ liệu")
    tpl = para(doc, "Chia đoạn (knowledge/chunking.py)")
    bullet = para(doc, "Một chiều, từ đám mây về Kho.")
    last = h
    for text in SECTION:
        last = doc.para_after(last, tpl, text)
    for text in BULLETS:
        last = doc.para_after(last, bullet, text)
    for text in AFTER:
        last = doc.para_after(last, tpl, text)

    # ---- 7.5, 7.6
    t = doc.table("Tải lên Kho Dữ liệu")
    cell_replace(doc, t, "Tải lên Kho Dữ liệu", 2, "pdf, txt, md, docx; tối đa 50 MB",
                 "pdf, txt, md, docx; tối đa 50 MB. Từ ac2a7ae (mục 7.8): lưu mọi định dạng trong DATA_STORE_EXTENSIONS, "
                 "chỉ bốn định dạng trên được RAG")
    t = doc.table("Quy trình thẩm định")
    r = doc.find_row(t, "Metadata: nguồn, chủ sở hữu")
    doc.set_cell(t, r, 1, "Đoạn tri thức có tên tài liệu, mục, mô hình embedding. Metadata theo mẫu cho từng tệp Kho Dữ liệu "
                          "(tác giả, ngày, số hiệu, phân loại theo Dublin Core; mục 7.8, chưa triển khai); chưa đưa metadata vào "
                          "đoạn tri thức và trích dẫn, chưa có hiệu lực, phiên bản", code=False)

    # ---- 9.4
    box = doc.find("Nâng cấp lên bản ngày 09/12/2026", "tbl")
    doc.note_after(box, "Lưu ý",
                   f"Nâng cấp lên bản ngày {DATE} (Metadata cho Kho Dữ liệu, iThunder-AI-OS ac2a7ae; chưa triển khai tại Tổ "
                   "chức nào): gói triển khai AI Platform dùng chung, 8 tệp (aiplatform.py, config.py, data_meta/), cùng cách "
                   "dùng như gói ngày 09/12/2026, ORGID bắt buộc. check chỉ nhận bản đang chạy c6a5060 (hoặc 52eabe7) theo "
                   "SHA-256 từng tệp, kiểm tra thêm quyền chủ bảng iAIP_data_meta_*, báo máy có ffprobe hay không; apply sao "
                   "lưu vào .backup-ac2a7ae-<giờ>, khởi động lại, tạo bảng Metadata, kiểm tra /api/data/metadata/templates "
                   "(401); rollback gỡ data_meta/, giữ bảng và các thư mục .metadata/ (triển khai lại thì dùng tiếp). Gói không "
                   "sửa .env, không cần thư viện mới. Nếu triển khai cùng gói Web 6.12.11 thì chạy gói AI Platform trước; ứng "
                   "dụng 6.12.11 hiện phần Metadata ngay khi AI Platform bật. Đã thử trên máy chuẩn bị gói ngày "
                   f"{DATE} (bản c6a5060 chạy thật, CSDL cục bộ): check, apply, chạy lại báo đã mới, rollback, tệp sửa tay thì "
                   "dừng; chưa thử EDITION=edu.", blank_template=blank_para(doc))

    # ---- 10.1
    p = para(doc, "Kết nối Kho đám mây: thông tin đăng nhập mã hóa, không trả về qua API")
    doc.para_after(p, p, f"{LBL} Metadata cho Kho Dữ liệu: quyền theo Kho, sửa ở kho cấp Tổ chức và phân vùng ghi nhật ký "
                         "data.metadata.*; tệp gốc chỉ hiển thị trực tiếp với định dạng an toàn, HTML, SVG, XML, Office luôn "
                         "tải xuống kèm nosniff (mục 7.8).")

    # ---- 11.1
    t = doc.table("$AIP tests/identity/run_all.py")
    cell = t.cell(0, 0)
    lines = [doc.text_of(x) for x in cell._tc.findall(qn("w:p"))]
    i = lines.index("$AIP tests/storage_links/test_storage_links.py   # thêm RCLONE_BIN=<rclone>: chạy rclone thật")
    lines.insert(i + 1, "$AIP tests/data_meta/test_data_meta.py   # Metadata Kho Dữ liệu; phần 4 dùng PostgreSQL thật nếu có")
    doc.set_code(t, lines)
    t = doc.table("Kết quả ngày 20/11/2026")
    r = doc.find_row(t, "tests/storage_links/test_storage_links.py")
    r = doc.add_row(t, ["tests/data_meta/test_data_meta.py", f"Đạt (15 nhóm, {DATE})",
                        "Mẫu, tệp .metadata, quyền, API với bộ giả lập; phần 4: chỉ mục trên PostgreSQL thật, mã Tổ chức tạm, "
                        "dọn sạch"], like=r, after=r)
    doc.add_row(t, ["tests/identity/test_22_data_metadata.py", f"Đạt ({DATE})",
                    "Metadata gắn vào AI Platform: quyền Kho thật trên OpenLDAP giả lập, PostgreSQL thay bằng bộ nhớ trong; mọi "
                    "loại tệp, xem trực tiếp an toàn, thùng rác"], like=r, after=r)

    # ---- Phụ lục A.2
    t = doc.table("GET /api/data/files, /file/text, /file/raw")
    cell_replace(doc, t, "GET /api/data/files, /file/text, /file/raw", 1,
                 "Danh sách theo từng cấp thư mục (subdir), nội dung, tệp gốc",
                 "Danh sách theo từng cấp thư mục (subdir), nội dung, tệp gốc. Từ ac2a7ae: mọi loại tệp; mỗi tệp thêm "
                 "rag_capable, inline, has_meta, meta_title, meta_template, kết quả thêm rag_extensions, metadata_enabled; "
                 "/file/raw chỉ trả inline với định dạng an toàn (mục 7.8)")
    r = doc.find_row(t, "DELETE /api/data/rag-chunks")
    for row in [["GET /api/data/metadata/templates?domain=",
                 "Metadata cho Kho Dữ liệu (mục 7.8, chưa triển khai): mẫu dùng được, mẫu mặc định của Kho, có được quản lý "
                 "mẫu không"],
                ["POST /api/data/metadata/templates; PUT, DELETE /api/data/metadata/templates/{key}",
                 "Quản lý mẫu: DATA_META_TEMPLATE_ROLES mọi mẫu; DATA_META_SCOPED_TEMPLATE_ROLES mẫu của Kho mình quản trị"],
                ["GET, PUT, DELETE /api/data/metadata?domain=&path=",
                 "Metadata và thông tin kỹ thuật của tệp; lưu {template, values, extra} và xóa cần quyền quản trị Kho"],
                ["GET /api/data/metadata/export, /search; POST /api/data/metadata/reindex",
                 "Dublin Core XML của tệp; tìm theo metadata trong các Kho được đọc (q, domain, template, limit); lập lại chỉ "
                 "mục của Kho từ .metadata/*.json"]]:
        r = doc.add_row(t, row, like=r, after=r)

    # ---- Phụ lục B
    t = doc.table("langchain_pg_collection, langchain_pg_embedding")
    r = doc.find_row(t, "iAIP_storage_links")
    doc.add_row(t, ["iAIP_data_meta_templates, iAIP_data_metadata",
                    "Metadata cho Kho Dữ liệu: mẫu của Tổ chức; chỉ mục tìm kiếm (nguồn gốc là các tệp .metadata/*.json, dựng "
                    "lại được; mục 7.8)", "mã nguồn"], like=r, after=r)

    # ---- Phụ lục C
    t = doc.table("MODEL_ROUTER_ENABLED, MODEL_ROUTER_DEFAULT_AUTO")
    r = doc.find_row(t, "MODEL_ROUTER_ENABLED")
    doc.add_row(t, ["Metadata cho Kho Dữ liệu", "DATA_META_ENABLED, DATA_META_TEMPLATE_ROLES, DATA_META_SCOPED_TEMPLATE_ROLES, "
                    "DATA_META_FFPROBE, DATA_STORE_EXTENSIONS (mục 7.8)"], like=r, after=r)
    t = doc.table("Phiên JWT")
    cell_replace(doc, t, "Tệp Kho Dữ liệu", 1, "50 MB; pdf, txt, md, docx",
                 "50 MB; pdf, txt, md, docx (từ ac2a7ae: lưu mọi định dạng trong DATA_STORE_EXTENSIONS, 47 mặc định; chỉ bốn "
                 "định dạng trên được RAG)")
    r = len(t.rows) - 1
    doc.add_row(t, ["Metadata cho Kho Dữ liệu", "40 trường mỗi mẫu; văn bản 500 ký tự, đoạn văn 5.000 ký tự; 30 thẻ; 50 lựa "
                    "chọn; tệp .metadata 512 KB; SHA-256 với tệp tới 512 MB; ffprobe 15 giây; tìm mặc định 50, tối đa 200 kết "
                    "quả; lập lại chỉ mục tối đa 200.000 tệp"], like=r, after=r)

    # ---- Phụ lục G
    t = doc.table("Căn cứ chính của nội dung hiện trạng")
    cell_replace(doc, t, "Mã nguồn ai-platform", 0, "ứng dụng Linux (ai-workspace PR #36)",
                 "ứng dụng Linux (ai-workspace PR #36), Metadata cho Kho Dữ liệu (iThunder-AI-OS PR #16, ai-workspace PR #38), "
                 "giao diện AI Workspace 6.12.11 (ai-workspace PR #40, #41)")

    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = tl2(src, os.path.join(out, T2[:-5] + ".src.docx"))
    print("tl2", len(d.changes), "thay đổi")
    for c in d.changes:
        if c != "-":
            print("  -", c)
