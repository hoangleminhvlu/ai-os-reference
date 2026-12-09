# -*- coding: utf-8 -*-
"""TL2 bản 0.32 (09/12/2026): ứng dụng AI Workspace cho Linux (Tauri 2, WebKitGTK 4.1: AppImage, .deb) build trên GitHub
Actions Ubuntu 22.04 (ai-workspace PR #36, hợp nhất 09/12/2026, main 7e112c6; workflow .github/workflows/linux.yml), kết quả
lần chạy 48263558937 trên mã 6.12.9; release.sh --linux.
- Trang bìa; "Những điểm mới trong bản 0.32"; bảng hướng dẫn đọc; 1.1; 3.3; 4.6 (tiêu đề, đoạn dẫn, bảng nền tảng: hàng
  Linux, bộ công cụ, build và chạy thử, bộ phát hành --linux, mã định danh, mục mới "Linux trên GitHub Actions"); Phụ lục G.
Đầu vào: TL2 bản 0.31 ĐÃ điền mục lục. Đầu ra: bản 0.32 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v032.py <TL2_v031.docx> <thư mục ra>"""
import copy
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, clone_heading, new_section, unfill_toc  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
DATE, VER = "09/12/2026", "6.12.9"
WF = ".github/workflows/linux.yml"


def para(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def code_lines(doc, needle):
    t = doc.table(needle)
    return t, [doc.text_of(p) for p in t.cell(0, 0)._tc.findall(qn("w:p"))]


def insert_after(lines, needle, new):
    i = [k for k, s in enumerate(lines) if needle in s]
    if len(i) != 1:
        raise SystemExit(f"dòng '{needle}' thấy {len(i)} lần")
    return lines[:i[0] + 1] + new + lines[i[0] + 1:]


def tl2(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.32, bản dự thảo ngày {DATE} (cập nhật bản 0.31: ứng dụng Linux AppImage, .deb build trên GitHub Actions)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 f"AI Workspace {VER} và AI Platform nhánh main ngày {DATE} (iThunder-AI-OS c6a5060, sau PR #13 Bản Giáo dục và "
                 "PR #15; ai-workspace 7e112c6, sau PR #27, #30 đến #35, PR #26 build Apple và PR #36 ứng dụng Linux; bản Web "
                 f"đang triển khai như 8e47a30); AI-TECH Center và các Tổ chức đã triển khai ngày {DATE} bằng gói triển khai "
                 "dùng chung (mục 9.4)")

    new_section(doc, "Những điểm mới trong bản 0.31", "Những điểm mới trong bản 0.32",
                f"AI Workspace có thêm ứng dụng Linux (Tauri 2, WebKitGTK): gói AppImage và .deb build trên máy Ubuntu 22.04 "
                f"của GitHub Actions (ai-workspace PR #36, hợp nhất ngày {DATE}), chạy độc lập như ứng dụng Windows, không cần "
                "bản Web hay NGINX trên máy người dùng. AI Platform không đổi so với bản 0.31:",
                "Ứng dụng AI Workspace cho iOS, iPadOS (Capacitor) và macOS",
                "Workflow .github/workflows/apple.yml: iOS",
                [(f"Workflow {WF}: AppImage, .deb (glibc 2.35), chạy thử bằng Xvfb, chẩn đoán, ảnh chụp; release.sh --linux",
                  "4.6"),
                 ("Trang Web khi đóng và thông báo khuyến nghị có nút tải Desktop App cho Linux (khi triển khai lại bản Web)",
                  "4.6")])

    # ---- Bảng hướng dẫn đọc, 1.1, 3.3
    t = doc.table("Đóng gói, phát hành ứng dụng Windows, Android; build iOS, iPadOS, macOS")
    doc.set_cell(t, doc.find_row(t, "Đóng gói, phát hành ứng dụng Windows, Android; build iOS"), 0,
                 "Đóng gói, phát hành ứng dụng Windows, Android, Linux; build iOS, iPadOS, macOS", code=False)
    t = doc.table("đóng gói trong WSL Ubuntu; iOS, iPadOS, macOS build")
    r = doc.find_row(t, "đóng gói trong WSL Ubuntu; iOS, iPadOS, macOS build")
    doc.set_cell(t, r, 0, "Ứng dụng AI Workspace cho Windows 11 (Tauri 2) và Android (Capacitor 8), đóng gói trong WSL Ubuntu; "
                          "Linux (Tauri 2, AppImage, .deb) build trên GitHub Actions Ubuntu 22.04; iOS, iPadOS, macOS build "
                          "chưa ký trên GitHub Actions", code=False)
    t = doc.table("Bộ công cụ ứng dụng native")
    r = doc.find_row(t, "Bộ công cụ ứng dụng native")
    doc.set_cell(t, r, 1, "Windows: Rust stable, cargo-xwin, clang, lld, llvm, NSIS. Linux: libwebkit2gtk-4.1-dev và thư viện "
                          "đi kèm (chỉ để thử trong WSL; bản phát hành build trên GitHub Actions Ubuntu 22.04). Android: JDK 21, "
                          "Android SDK 36. iOS, macOS: máy macOS của GitHub Actions (Xcode 26.6), không cần máy Mac riêng",
                 code=False)

    # ---- 4.6
    h = doc.heading("4.6. Đóng gói ứng dụng Windows, Android và Apple")
    doc.set_para(h, "4.6. Đóng gói ứng dụng Windows, Android, Linux và Apple", note="4.6: tiêu đề")
    p = para(doc, "Cùng mã nguồn ai-work được đóng gói thành ứng dụng máy trạm")
    doc.replace_in(p, "Bản iOS, iPadOS, macOS build chưa ký trên GitHub Actions (cuối mục này).",
                   "Bản Linux (AppImage, .deb) và bản iOS, iPadOS, macOS (chưa ký) build trên GitHub Actions (cuối mục này).")

    t = doc.table("Biên dịch chéo trong WSL bằng cargo-xwin")
    r = doc.find_row(t, "JDK 21, Android SDK 36 trong WSL")
    doc.add_row(t, ["Linux x86_64", "src-tauri/, Tauri 2 (WebKitGTK 4.1); AppImage, .deb; Ubuntu 22.04, Debian 12 trở lên",
                    f"GitHub Actions ubuntu-22.04 ({WF}); trong WSL chỉ để thử (npm run linux:build)",
                    "[[ĐANG PHÁT TRIỂN]]"], like=r, after=r, note="4.6: hàng Linux")

    t, lines = code_lines(doc, "# Trình giả lập (tùy chọn)")
    lines = insert_after(lines, "cargo install --locked cargo-xwin",
                         ["# Linux (chỉ để thử trong WSL; bản phát hành build trên GitHub Actions Ubuntu 22.04)",
                          "sudo apt install libwebkit2gtk-4.1-dev libxdo-dev libssl-dev libayatana-appindicator3-dev \\",
                          "  librsvg2-dev patchelf file"])
    doc.set_code(t, lines)
    t, lines = code_lines(doc, "npm run win:dev")
    lines = insert_after(lines, "npm run win:dev",
                         ["npm run linux:build         # AppImage, .deb để thử: src-tauri/target/release/bundle/",
                          "npm run linux:dev           # Vite dev + bản debug Linux, cửa sổ hiện qua WSLg"])
    lines = insert_after(lines, "release.sh --android",
                         ["LINUX_DIR=<thư mục artifact> bash scripts/native/release.sh --linux [--copy-windows]"
                          "   # AppImage + .deb từ CI + TL1"])
    doc.set_code(t, lines)

    p = para(doc, "scripts/native/release.sh có ba chế độ")
    doc.replace_in(p, "có ba chế độ", "có bốn chế độ")
    p = para(doc, "Chế độ --windows và --android (dùng cho trang phát hành)")
    doc.para_after(p, p,
                   "Chế độ --linux không build: lấy AppImage, .deb trong thư mục LINUX_DIR (tải artifact linux-x86_64 của "
                   "CI bằng gh run download), dừng nếu chương trình cần glibc mới hơn 2.35, tạo release/<phiên bản>-Linux/ và "
                   "iThunder-AI-Workspace-<phiên bản>-Linux.zip gồm …-Linux-x86_64.AppImage, …-Linux-amd64.deb, TL1 (PDF), "
                   "HUONG_DAN_CAI_DAT.txt (mẫu HUONG_DAN_CAI_DAT_LINUX.txt) và SHA256SUMS.txt; hai tệp văn bản giữ xuống dòng "
                   "LF để sha256sum -c đọc được.")

    p = para(doc, "Mã định danh thử nghiệm vn.aitech.aiworkspace dùng chung")
    doc.replace_in(p, "dùng chung cho Windows, Android, iOS, macOS;", "dùng chung cho Windows, Linux, Android, iOS, macOS;")

    # Mục mới "Linux trên GitHub Actions", trước mục iOS, iPadOS, macOS
    apple = doc.find("iOS, iPadOS, macOS trên GitHub Actions", "p")
    hh = clone_heading(doc, "iOS, iPadOS, macOS trên GitHub Actions", apple.getprevious(), "Linux trên GitHub Actions")
    tpl = para(doc, "AI Platform phải bật CLIENT_APP_ORIGINS")
    body = para(doc, "có bốn chế độ")
    item = para(doc, "SHA256SUMS.txt: mã SHA-256 của hai tệp cài đặt.")
    x = doc.para_after(hh, body,
                       f"[[ĐANG PHÁT TRIỂN]] Ứng dụng Linux dùng cùng dự án Tauri với bản Windows, giao diện đóng gói bên trong "
                       "(nguồn tauri://localhost, đã có trong CLIENT_APP_ORIGINS), gọi thẳng AI Gateway do người dùng nhập; máy "
                       f"người dùng không cần NGINX hay bản Web trên http://localhost. Workflow {WF} (ai-workspace PR #36, hợp "
                       f"nhất ngày {DATE}) build trên máy ubuntu-22.04 của GitHub Actions khi đẩy nhánh linux-*, khi PR sửa "
                       "src-tauri/, scripts/native/apple/, package.json, hoặc chạy tay. Bản build trong WSL Ubuntu 26.04 cần glibc "
                       "2.39 nên không chạy trên Ubuntu 22.04, 24.04 của người dùng; bản phát hành phải lấy từ CI. Mỗi lần chạy:")
    for m in ["Gói: iThunder-AI-Workspace-<phiên bản>-Linux-x86_64.AppImage (kèm GStreamer cho camera, video) và "
              "…-Linux-amd64.deb (gói i-thunder-ai-workspace, chương trình /usr/bin/ai-workspace, phụ thuộc "
              "libwebkit2gtk-4.1-0, libgtk-3-0), kèm SHA256SUMS.txt, glibc.txt và thông tin gói; CI dừng nếu chương trình "
              "cần glibc mới hơn 2.35.",
              "Chạy thử: cài gói .deb có chèn diag.js (dùng chung với bản Apple), mở ứng dụng trên màn hình ảo Xvfb với phiên "
              "D-Bus và GNOME Keyring, chụp màn hình, in báo cáo chẩn đoán.",
              "Tải kết quả ở mục Artifacts của lần chạy (linux-x86_64), giữ 14 ngày; dùng làm đầu vào cho release.sh --linux."]:
        x = doc.clone_after(x, item, m)
    x = doc.para_after(x, tpl,
                       "Camera, micro: WebKitGTK mặc định tắt và từ chối yêu cầu quyền; src-tauri/src/lib.rs (mô-đun "
                       "linux_media, chỉ build cho Linux) bật enable-media-stream, enable-webrtc và cho phép yêu cầu camera, "
                       "micro (FaceID, gọi thoại, video), các quyền khác giữ mặc định. Khóa thiết bị (CryptoKey trong "
                       "IndexedDB) cần dịch vụ khóa của máy (GNOME Keyring, libsecret); thiếu thì ứng dụng kiểm tra người thật "
                       "như bản Web.")
    x = doc.para_after(x, tpl,
                       "Trang Web khi đóng và thông báo khuyến nghị nhận máy Linux (trừ Android, ChromeOS) và có nút Desktop "
                       "App cho Linux (…-Linux.zip); nút này chỉ có sau khi Tổ chức triển khai lại bản Web từ main 7e112c6 trở "
                       "đi.")
    gap = copy.deepcopy(blank_para(doc))
    x.addnext(gap)
    doc.note_after(gap, "Lưu ý",
                   f"Kết quả ngày {DATE} trên mã {VER} (lần chạy 48263558937): build AppImage 94 MB và .deb 4,6 MB đạt; chương "
                   "trình cần glibc 2.34; ứng dụng cài từ .deb mở trang Đăng nhập (ô nhập địa chỉ AI Gateway); có secure "
                   "context, WebCrypto, API camera; khóa thiết bị ký được (với GNOME Keyring); https, http IP nội bộ (WebKitGTK "
                   "không chặn Mixed Content), http loopback đều trả 200. Trong WSL (WSLg) ứng dụng cũng mở được. Chưa thử "
                   "trên máy Linux thật: camera, FaceID, gọi thoại, video, khóa thiết bị khi không có GNOME Keyring; gói chưa "
                   "ký số.",
                   blank_template=blank_para(doc))

    # ---- Phụ lục G (nguồn)
    p = para(doc, "Mã nguồn ai-platform (AI Platform 6.11.18), ai-work")
    doc.replace_in(p, "build iOS, iPadOS, macOS trên GitHub Actions (ai-workspace PR #26)",
                   "build iOS, iPadOS, macOS trên GitHub Actions (ai-workspace PR #26), ứng dụng Linux (ai-workspace PR #36)")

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
