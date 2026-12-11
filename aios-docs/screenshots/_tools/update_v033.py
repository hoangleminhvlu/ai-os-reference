# -*- coding: utf-8 -*-
"""TL2 bản 0.33 (11/12/2026): giao diện mới của AI Workspace 6.12.11 (ai-workspace PR #40 giao diện, PR #41 phiên bản, main
75cbd41): thông tin người dùng và Đăng xuất dưới Logo, mục Định danh một mục, trang Kho Dữ liệu /data, thanh bên phải tạm ẩn;
ứng dụng 6.12.11 đăng trên GitHub Releases ngày 11/12/2026 kèm TL1 0.35. AI Platform đang triển khai không đổi.
- Trang bìa; "Những điểm mới trong bản 0.33"; 4.6 (đoạn dẫn, giao diện 6.12.11, phiên bản, GitHub Releases, đóng gói lại);
  A.2 (rag-summary).
Đầu vào: TL2 bản 0.32 ĐÃ điền mục lục. Đầu ra: bản 0.33 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v033.py <TL2_v032.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import new_section, unfill_toc  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
DATE, VER = "11/12/2026", "6.12.11"
LBL = "[[ĐANG PHÁT TRIỂN]]"


def para(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.33, bản dự thảo ngày {DATE} (cập nhật bản 0.32: giao diện mới của AI Workspace {VER}, trang Kho Dữ liệu)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 "AI Platform đã triển khai ngày 09/12/2026 tại AI-TECH Center và các Tổ chức bằng gói triển khai dùng chung "
                 "(iThunder-AI-OS c6a5060, sau PR #13 Bản Giáo dục và PR #15; mục 9.4), bản Web đang triển khai như 8e47a30; "
                 f"AI Workspace {VER} nhánh main ngày {DATE} (ai-workspace 75cbd41, sau PR #38 Metadata, #40 giao diện mới, #41 "
                 "phiên bản), ứng dụng Windows, Linux, Android đăng trên GitHub Releases, bản Web chưa triển khai. Nhánh main "
                 "iThunder-AI-OS ac2a7ae (Metadata Kho Dữ liệu, PR #16) chưa triển khai, chưa mô tả trong tài liệu này")

    new_section(doc, "Những điểm mới trong bản 0.32", "Những điểm mới trong bản 0.33",
                f"Giao diện AI Workspace {VER} được sắp xếp lại {LBL} (ai-workspace PR #40, hợp nhất ngày {DATE}); ứng dụng "
                f"Windows, Linux, Android {VER} đăng trên GitHub Releases ngày {DATE}. Giao diện mới dùng các API sẵn có: AI "
                "Platform không đổi so với bản 0.32, không cần triển khai lại:",
                "AI Workspace có thêm ứng dụng Linux (Tauri 2, WebKitGTK)",
                "Workflow .github/workflows/linux.yml: AppImage, .deb",
                [("Thông tin người dùng và Đăng xuất dưới Logo; mục Định danh một mục theo quyền identity.users.read; trang Kho "
                  "Dữ liệu /data thay thanh bên phải (tạm ẩn)", "4.6, A.2"),
                 (f"Ứng dụng {VER} trên GitHub Releases (ba tệp ZIP, kèm TL1 0.35); đóng gói lại không build lại tệp cài", "4.6"),
                 ("Bản Web của các Tổ chức chưa triển khai giao diện mới; khi triển khai, dùng gói Web dùng chung, không cần gói "
                  "AI Platform", "4.6, 9.4")])

    # ---- 4.6
    p = para(doc, "Bản 6.12.9 cho Windows và Android được build ngay trong WSL Ubuntu")
    doc.replace_in(p, "Bản 6.12.9 cho Windows và Android được build ngay trong WSL Ubuntu",
                   f"Bản {VER} (ngày {DATE}) cho Windows và Android được build ngay trong WSL Ubuntu")
    doc.para_after(p, p,
                   f"Giao diện từ {VER} {LBL} (ai-workspace PR #40): khối người dùng (họ tên, Mã ID, vai trò, Đăng xuất) nằm ngay "
                   "dưới Logo trong src/workspace/LeftSidebar.jsx, nên trên điện thoại luôn thấy được; cuối thanh chỉ còn "
                   "ZoomControl khi chạy trong Tauri. Mục Định danh hiện một mục: Quản trị Định danh (/identity?tab=users) "
                   "nếu phiên có quyền identity.users.read, ngược lại Hồ sơ cá nhân (/identity?tab=me). Kho Dữ liệu thành trang "
                   "/data (src/pages/DataStoreManager.jsx, danh sách src/workspace/DataBrowser.jsx, trình xem FileViewer.jsx; "
                   "tham số ?store=<Kho>), mở từ thanh bên trái, thẻ thông tin Kho hoặc lệnh /data; trang dùng lại "
                   "useDataStore và các API /api/data/*, /api/rag/sync-directory. Thanh bên phải tạm ẩn bằng hằng "
                   "SHOW_RIGHT_SIDEBAR = false (src/workspace/RightSidebar.jsx, còn khung rỗng để dùng sau). Logo hiển thị theo "
                   "khung tỷ lệ 3:1 (ảnh logo.png không đổi). Đã thử với AI Gateway giả lập (mock_docs.py) trên màn hình máy "
                   "tính và điện thoại; chưa thử trên máy, điện thoại thật và nút Đồng bộ của trang /data với AI Gateway thật. "
                   "Bản Web của các Tổ chức vẫn là 8e47a30 (còn thanh bên phải) cho tới khi triển khai gói Web mới.")

    p = para(doc, "Phiên bản lấy theo package.json (6.12.9,")
    doc.replace_in(p, "(6.12.9,", f"({VER},")
    doc.replace_in(p, "(61209)", "(61211)")

    p = para(doc, "GitHub Releases: bản 6.12.9 được đăng tại")
    doc.set_para(p, f"GitHub Releases: bản mới nhất {VER} được đăng ngày {DATE} tại "
                    f"https://github.com/hoangleminhvlu/ai-workspace/releases (thẻ v{VER} ở main 75cbd41, đánh dấu Latest), kèm ba "
                    "tệp ZIP Windows, Android, Linux; ghi chú phát hành ghi mã SHA-256 của từng tệp ZIP, dấu vân tay chứng thư APK "
                    "và kênh góp ý (Wiki, Email, Issues). Khi đóng gói lại cùng phiên bản (ví dụ thay tài liệu TL1), tải tệp mới "
                    "đè lên (gh release upload --clobber) và sửa mã SHA-256 trong ghi chú. Kho ai-workspace công khai: không đưa "
                    "địa chỉ nội bộ, khóa, dữ liệu người dùng vào mã nguồn hay ghi chú phát hành.")
    doc.para_after(p, p,
                   "Đóng gói lại chỉ để thay TL1: --windows, --android luôn build lại nên mã SHA-256 của bộ cài, APK đổi. Muốn "
                   "giữ nguyên tệp cài đã build (như bộ 6.12.11 ngày 11/12/2026), chép tệp cài cũ ra chỗ khác rồi làm lại các "
                   "bước còn lại của release.sh: chép TL1 mới, sinh HUONG_DAN_CAI_DAT.txt từ mẫu, SHA256SUMS.txt, zip; dấu vân "
                   "tay chứng thư APK lấy bằng apksigner verify --print-certs (cần ANDROID_HOME, ví dụ ~/Android/Sdk). Bản Linux "
                   "dùng --linux với LINUX_DIR trỏ tới bản chép của AppImage, .deb.")

    # ---- A.2
    t = doc.table("GET /api/sidebar/rag-summary")
    doc.set_cell(t, doc.find_row(t, "GET /api/sidebar/rag-summary"), 1,
                 "Tóm tắt thanh bên (giao diện AI Workspace hiện không gọi, kể cả 6.12.9)")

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
