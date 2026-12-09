# -*- coding: utf-8 -*-
"""TL2 bản 0.31 (09/12/2026): build ứng dụng iOS, iPadOS, macOS chưa ký trên GitHub Actions (ai-workspace PR #26, hợp nhất
09/12/2026, main afff863; workflow .github/workflows/apple.yml), kết quả lần chạy 48235664122 trên mã 6.12.9.
- Trang bìa; "Những điểm mới trong bản 0.31"; bảng hướng dẫn đọc; 1.1 (bảng thành phần), 3.3 (bộ công cụ); 4.6 (tiêu đề, đoạn
  dẫn, bảng nền tảng: iOS ĐANG PHÁT TRIỂN + hàng macOS, Info.plist, mục mới "iOS, iPadOS, macOS trên GitHub Actions");
  Phụ lục G (nguồn). Mã ứng dụng Windows, Android, Web không đổi.
Đầu vào: TL2 bản 0.30 ĐÃ điền mục lục. Đầu ra: bản 0.31 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL2.
    python update_v031.py <TL2_v030.docx> <thư mục ra>"""
import copy
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import blank_para, clone_heading, new_section, unfill_toc  # noqa: E402

T2 = "iThunder_AI_OS_TL2_Cai_dat_va_Van_hanh_AI_Platform.docx"
DATE, VER = "09/12/2026", "6.12.9"
WF = ".github/workflows/apple.yml"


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
                 f"0.31, bản dự thảo ngày {DATE} (cập nhật bản 0.30: build ứng dụng iOS, iPadOS, macOS chưa ký trên GitHub "
                 "Actions)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 f"AI Workspace {VER} và AI Platform nhánh main ngày {DATE} (iThunder-AI-OS c6a5060, sau PR #13 Bản Giáo dục và "
                 "PR #15; ai-workspace afff863, sau PR #27, #30 đến #35 và PR #26 build Apple; mã ứng dụng, bản Web như 8e47a30); "
                 f"AI-TECH Center và các Tổ chức đã triển khai ngày {DATE} bằng gói triển khai dùng chung (mục 9.4)")

    new_section(doc, "Những điểm mới trong bản 0.30", "Những điểm mới trong bản 0.31",
                f"Ứng dụng AI Workspace cho iOS, iPadOS (Capacitor) và macOS (Tauri) được build chưa ký trên máy macOS của GitHub "
                f"Actions (ai-workspace PR #26, hợp nhất ngày {DATE}), không cần máy Mac. Ứng dụng Windows, Android, bản Web và "
                "AI Platform không đổi so với bản 0.30:",
                "AI-TECH Center và các Tổ chức đã triển khai AI Platform (iThunder-AI-OS main c6a5060)",
                "Bản Web đóng mặc định, mở lại cho từng Tổ chức bằng WEB_APP_ACCESS",
                [(f"Workflow {WF}: iOS, iPadOS (.ipa chưa ký, trình giả lập iPhone, iPad) và macOS (.dmg, .app universal), "
                  "chẩn đoán và ảnh chụp màn hình", "4.6"),
                 (f"Kết quả build và chẩn đoán trên mã {VER}; ký, TestFlight, notarize là Giai đoạn 2 (cần Apple Developer)",
                  "4.6")])

    # ---- Bảng hướng dẫn đọc, 1.1, 3.3
    t = doc.table("Đóng gói, phát hành ứng dụng Windows, Android")
    doc.set_cell(t, doc.find_row(t, "Đóng gói, phát hành ứng dụng Windows, Android"), 0,
                 "Đóng gói, phát hành ứng dụng Windows, Android; build iOS, iPadOS, macOS", code=False)
    t = doc.table("đóng gói trong WSL Ubuntu; iOS cần macOS")
    r = doc.find_row(t, "đóng gói trong WSL Ubuntu; iOS cần macOS")
    doc.set_cell(t, r, 0, "Ứng dụng AI Workspace cho Windows 11 (Tauri 2) và Android (Capacitor 8), đóng gói trong WSL Ubuntu; "
                          "iOS, iPadOS, macOS build chưa ký trên GitHub Actions", code=False)
    t = doc.table("Bộ công cụ ứng dụng native")
    r = doc.find_row(t, "Bộ công cụ ứng dụng native")
    doc.set_cell(t, r, 1, "Windows: Rust stable, cargo-xwin, clang, lld, llvm, NSIS. Android: JDK 21, Android SDK 36. iOS, "
                          "macOS: máy macOS của GitHub Actions (Xcode 26.6), không cần máy Mac riêng", code=False)

    # ---- 4.6
    h = doc.heading("4.6. Đóng gói ứng dụng Windows và Android")
    doc.set_para(h, "4.6. Đóng gói ứng dụng Windows, Android và Apple", note="4.6: tiêu đề")
    p = para(doc, "Cùng mã nguồn ai-work được đóng gói thành ứng dụng máy trạm")
    doc.replace_in(p, "các script ở scripts/native/.",
                   "các script ở scripts/native/. Bản iOS, iPadOS, macOS build chưa ký trên GitHub Actions (cuối mục này).")

    t = doc.table("Biên dịch chéo trong WSL bằng cargo-xwin")
    r = doc.find_row(t, "macOS và Xcode; WSL chỉ đồng bộ mã nguồn")
    doc.set_cell(t, r, 1, "ios/, Capacitor 8 (Swift Package Manager); iPhone, iPad", code=False)
    doc.set_cell(t, r, 2, f"GitHub Actions macos-26, Xcode 26.6 ({WF}); WSL chỉ đồng bộ mã nguồn", code=False)
    doc.set_cell(t, r, 3, "[[ĐANG PHÁT TRIỂN]]", code=False)
    doc.set_cell(t, r, 0, "iOS, iPadOS", code=False)
    doc.add_row(t, ["macOS", "src-tauri/, Tauri 2 (WKWebView); .dmg, .app universal, macOS 11 trở lên",
                    "GitHub Actions macos-26 (cùng workflow)", "[[ĐANG PHÁT TRIỂN]]"], like=r, after=r,
                note="4.6: hàng macOS")

    p = para(doc, "Mã định danh thử nghiệm vn.aitech.aiworkspace dùng chung")
    doc.replace_in(p, "dùng chung cho Windows, Android, iOS;", "dùng chung cho Windows, Android, iOS, macOS;")
    p = para(doc, "iOS bật NSAllowsLocalNetworking")
    doc.replace_in(p, "iOS bật NSAllowsLocalNetworking.",
                   "iOS bật NSAllowsLocalNetworking và NSAllowsArbitraryLoadsInWebContent (gọi AI Gateway On-Premise qua http "
                   "trong mạng nội bộ). Ứng dụng macOS có nguồn tauri://localhost, đã có trong CLIENT_APP_ORIGINS.")

    # Mục mới cuối 4.6
    anchor = doc.heading("5. Cấu hình").getprevious()
    hh = clone_heading(doc, "Bộ phát hành dùng thử", anchor, "iOS, iPadOS, macOS trên GitHub Actions")
    tpl = para(doc, "AI Platform phải bật CLIENT_APP_ORIGINS")          # gạch đầu dòng
    body = para(doc, "scripts/native/release.sh có ba chế độ")         # đoạn thường
    item = para(doc, "SHA256SUMS.txt: mã SHA-256 của hai tệp cài đặt.")
    x = doc.para_after(hh, body,
                       f"[[ĐANG PHÁT TRIỂN]] Không cần máy Mac: workflow {WF} (ai-workspace PR #26, hợp nhất ngày {DATE}) build "
                       "ứng dụng trên máy macos-26 của GitHub Actions (Xcode 26.6), chưa ký nên chưa cần tài khoản Apple Developer. "
                       "Workflow chạy khi đẩy nhánh apple-*, khi PR sửa ios/, src-tauri/, scripts/native/apple/, package.json, "
                       "capacitor.config.json, hoặc chạy tay (Run workflow); kho ai-workspace công khai nên máy macOS của GitHub "
                       "dùng miễn phí. Mỗi lần chạy tạo:")
    for m in ["iOS, iPadOS: bản Release cho iPhone thật không ký (iThunder-AI-Workspace-<phiên bản>-iOS-unsigned.ipa, chỉ để "
              "lưu, chưa cài được lên máy) và bản trình giả lập ký ad-hoc chạy trên iPhone 17, iPad (A16), iOS 26.5, chụp màn "
              "hình giao diện sáng và tối.",
              "macOS: .dmg và .app universal (Apple Silicon + Intel), macOS 11 trở lên, kèm SHA256SUMS.txt; mở bản chạy thử và "
              "chụp màn hình.",
              "Chẩn đoán: scripts/native/apple/diag.js chỉ chèn vào bản chạy thử (không có trong .ipa, .dmg), kiểm tra secure "
              "context, WebCrypto và IndexedDB cho khóa thiết bị, API camera, gọi AI Gateway qua https, http IP nội bộ và http "
              "loopback, gửi báo cáo về diag_server.py trên máy build.",
              "Tải kết quả ở mục Artifacts của lần chạy (ios-unsigned, macos-unsigned), giữ 14 ngày."]:
        x = doc.clone_after(x, item, m)
    x = doc.para_after(x, tpl,
                       "Cấu hình: ios/App/App/Info.plist yêu cầu arm64, khai báo ITSAppUsesNonExemptEncryption=false; macOS "
                       "dùng src-tauri/Info.plist (quyền camera, micro, mạng nội bộ), src-tauri/Entitlements.plist (dùng khi ký "
                       "Developer ID) và bundle.macOS trong tauri.conf.json. Mã định danh vn.aitech.aiworkspace dùng chung.")
    x = doc.para_after(x, body,
                       "[[ĐỊNH HƯỚNG]] Giai đoạn 2, cần tài khoản Apple Developer Program: ký bản iOS, phát hành qua TestFlight; "
                       "ký bản macOS bằng Developer ID và notarize. Khi gửi Apple duyệt, giải trình NSAllowsArbitraryLoadsInWebContent "
                       "là để gọi AI Gateway On-Premise trong mạng nội bộ của Tổ chức.")
    gap = copy.deepcopy(blank_para(doc))
    x.addnext(gap)
    doc.note_after(gap, "Lưu ý",
                   f"Kết quả ngày {DATE} trên mã {VER} (lần chạy 48235664122 và 48235667740): build iOS (iPhone thật, trình giả "
                   "lập) và macOS universal đạt; trang Đăng nhập 6.12.9 (ô nhập địa chỉ AI Gateway) hiện trên iPhone 17, iPad "
                   "(A16) và macOS; có secure context, WebCrypto, API camera; https, http IP nội bộ, http loopback đều trả 200; "
                   "khóa thiết bị (ECDSA trong IndexedDB) ký được trên macOS và trên iOS khi ký ad-hoc. Bản iOS hoàn toàn không "
                   "ký không lưu được khóa thiết bị (DataCloneError, WebKit cần Keychain) và lùi về kiểm tra người thật như bản "
                   "Web; bản ký ở Giai đoạn 2 dùng được khóa thiết bị. Trên iPhone, trang Đăng nhập chưa chừa vùng tai thỏ và "
                   "tràn mép phải: giao diện điện thoại đang được hoàn thiện. Chưa thử trên iPhone, máy Mac thật; camera, "
                   "FaceID, gọi video chưa thử (trình giả lập không có camera).",
                   blank_template=blank_para(doc))

    # ---- Phụ lục G (nguồn)
    p = para(doc, "Mã nguồn ai-platform (AI Platform 6.11.18), ai-work")
    doc.replace_in(p, "cấu hình triển khai 6.12.9 (iThunder-AI-OS PR #15, ai-workspace PR #35)",
                   "cấu hình triển khai 6.12.9 (iThunder-AI-OS PR #15, ai-workspace PR #35), build iOS, iPadOS, macOS trên "
                   "GitHub Actions (ai-workspace PR #26)")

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
