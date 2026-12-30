# -*- coding: utf-8 -*-
"""TL1 bản 0.34 (09/12/2026): ứng dụng AI Workspace cho máy tính Linux (Tauri: AppImage, .deb) bản thử nghiệm 6.12.9, build
trên GitHub Actions Ubuntu 22.04 (ai-workspace PR #36, hợp nhất 09/12/2026, main 7e112c6); TL2 0.32 mục 4.6 mô tả kỹ thuật.
Ứng dụng Windows, Android 6.12.9 không đổi. Nút tải bản Linux trên trang Web của Tổ chức có khi Tổ chức cập nhật bản Web.
- Trang bìa; bảng "Bạn muốn"; "Những điểm mới trong bản 0.34"; 2.4; 2.8 (tiêu đề, bảng thiết bị, Lưu ý, bộ phát hành,
  Cài đặt trên máy tính Linux, gỡ cài đặt); 12.1; Thuật ngữ.
Đầu vào: TL1 bản 0.33 ĐÃ điền mục lục. Đầu ra: bản 0.34 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL1.
    python update_tl1_v034.py <TL1_v033.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import new_section, unfill_toc  # noqa: E402

T1 = "iThunder_AI_OS_TL1_Huong_dan_su_dung_AI_Workspace.docx"
DATE, VER = "09/12/2026", "6.12.9"
APPIMG = f"iThunder-AI-Workspace-{VER}-Linux-x86_64.AppImage"
DEB = f"iThunder-AI-Workspace-{VER}-Linux-amd64.deb"


def para_with(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def tl1(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.table("Phiên bản tài liệu")
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.34, bản dự thảo ngày {DATE} (cập nhật bản 0.33: ứng dụng cho máy tính Linux, bản thử nghiệm)")
    doc.set_cell(t, doc.find_row(t, "Phiên bản phần mềm đối chiếu"), 1,
                 f"AI Platform nhánh main ngày {DATE} và AI Workspace Web nhánh main ngày {DATE} (bản Web đóng), đã triển "
                 f"khai tại AI-TECH Center và các Tổ chức ngày {DATE}; ứng dụng Windows và Android {VER} (đã gồm Bản Giáo "
                 f"dục, xem TL3); ứng dụng Linux {VER} bản thử nghiệm; ứng dụng iOS, iPadOS, macOS đang build thử, chưa phát "
                 "hành")

    t = doc.table("Cài ứng dụng AI Workspace trên máy tính Windows hoặc điện thoại Android")
    doc.set_cell(t, doc.find_row(t, "Cài ứng dụng AI Workspace trên máy tính Windows"), 0,
                 "Cài ứng dụng AI Workspace trên máy tính Windows, Linux hoặc điện thoại Android")

    new_section(doc, "Những điểm mới trong bản 0.33", "Những điểm mới trong bản 0.34",
                f"So với bản 0.33, AI Workspace có thêm ứng dụng cho máy tính Linux (Ubuntu, Debian và các bản tương "
                f"đương), bản thử nghiệm {VER}, cùng giao diện và chức năng như ứng dụng Windows. Ứng dụng Windows, Android "
                f"{VER} không đổi:",
                "So với bản 0.32, ứng dụng AI Workspace cho iPhone",
                "Ứng dụng cho iPhone, iPad, máy Mac: đang build thử, chưa phát hành",
                [("Ứng dụng cho máy tính Linux: gói .deb và AppImage, bản thử nghiệm", "2.4, 2.8, 12.1")])

    # ---- 2.4
    p = para_with(doc, "iPhone, iPad, máy Mac, Linux chưa có ứng dụng cài được")
    doc.replace_in(p, "iPhone, iPad, máy Mac, Linux chưa có ứng dụng cài được; bản cho iPhone, iPad, máy Mac đang build thử "
                      "(mục 2.8).",
                   "Máy Linux dùng ứng dụng Linux bản thử nghiệm (nút Linux Desktop có khi Tổ chức đã cập nhật bản Web, "
                   "hoặc tải ở trang phát hành, mục 2.8). iPhone, iPad, máy Mac chưa có ứng dụng cài được; bản cho các "
                   "thiết bị này đang build thử (mục 2.8).")
    p = para_with(doc, "Gateway rồi đăng nhập bằng PassCode như trước. iPhone, iPad, máy Mac chưa có ứng dụng")
    doc.replace_in(p, "iPhone, iPad, máy Mac chưa có ứng dụng cài được (đang build thử, mục 2.8).",
                   "Khi Tổ chức đã cập nhật bản Web, trang có thêm nút tải Desktop App cho Linux (bản thử nghiệm). iPhone, "
                   "iPad, máy Mac chưa có ứng dụng cài được (đang build thử, mục 2.8).")

    # ---- 2.8
    h = doc.heading("2.8. Cài đặt ứng dụng AI Workspace trên Windows và Android")
    doc.replace_in(h, "Windows và Android", "Windows, Linux và Android")
    t = doc.table("Máy Mac (macOS 11 trở lên")
    r = doc.find_row(t, "Điện thoại, máy tính bảng Android")
    doc.add_row(t, ["Máy tính Linux 64-bit (x86_64): Ubuntu 22.04, Debian 12 trở lên hoặc tương đương",
                    "WebKitGTK 4.1 (gói .deb tự cài kèm); AppImage cần libfuse2",
                    f"{DEB} hoặc {APPIMG} (bản thử nghiệm) [[ĐANG PHÁT TRIỂN]]"],
                like=r, after=r, note="2.8: hàng máy Linux")

    box = doc.find("Bản 6.12.9 đã được kiểm tra cài đặt, gỡ cài đặt", "tbl")
    body = doc.text_of(box).split(". ", 1)[1]
    doc.set_note(box, body + " Ứng dụng Linux 6.12.9 (bản thử nghiệm) được build trên Ubuntu 22.04, đã kiểm tra cài gói .deb, "
                 "mở trang Đăng nhập, khóa thiết bị và kết nối AI Gateway qua Internet và mạng nội bộ trên máy ảo không có "
                 "camera; chưa thử trên máy Linux thật (camera, FaceID, gọi thoại, video).")

    p = para_with(doc, "Windows.zip (Windows) hoặc")
    doc.set_para(p, f"Tải ở trang phát hành https://github.com/hoangleminhvlu/ai-workspace/releases/latest (hoặc nhận từ "
                    f"Quản trị viên) tệp nén cho thiết bị của bạn: **iThunder-AI-Workspace-{VER}-Windows.zip** (Windows), "
                    f"**iThunder-AI-Workspace-{VER}-Linux.zip** (Linux) hoặc **iThunder-AI-Workspace-{VER}-Android.zip** "
                    "(Android), giải nén, gồm:")
    p = para_with(doc, "Windows-x64-setup.exe (Windows) hoặc")
    doc.set_para(p, f"**iThunder-AI-Workspace-{VER}-Windows-x64-setup.exe** (Windows), **{DEB}** và **{APPIMG}** (Linux) "
                    f"hoặc **iThunder-AI-Workspace-{VER}-Android.apk** (Android): tệp cài đặt.")

    # Cài đặt trên máy tính Linux: trước "Cập nhật và gỡ cài đặt", cùng kiểu với phần Windows
    win_head = para_with(doc, "Cài đặt trên máy tính Windows")
    step1 = win_head.getnext()
    while "Bước 1" not in doc.text_of(step1):
        step1 = step1.getnext()
    anchor = para_with(doc, "Cập nhật và gỡ cài đặt").getprevious()
    h = doc.para_after(anchor, win_head, "Cài đặt trên máy tính Linux [[ĐANG PHÁT TRIỂN]]")
    s = doc.step_after(h, step1, 1, f"Tải và giải nén **iThunder-AI-Workspace-{VER}-Linux.zip** từ trang phát hành. Nên "
                                    "kiểm tra tệp: mở Terminal trong thư mục đã giải nén, chạy **sha256sum -c SHA256SUMS.txt**, "
                                    "mỗi tệp phải báo OK.")
    s = doc.step_after(s, step1, 2, f"Ubuntu, Debian (khuyến nghị): chạy **sudo apt install ./{DEB}**; apt tự cài thư viện "
                                    "cần thiết. Xong, mở **iThunder AI Workspace** trong danh sách ứng dụng. Bản Linux khác: "
                                    f"cho phép chạy tệp **{APPIMG}** (chuột phải, Properties, Allow executing; hoặc chmod +x) "
                                    "rồi mở tệp, không cần cài; nếu báo thiếu FUSE, cài gói libfuse2.")
    doc.step_after(s, step1, 3, "Lần đầu mở, nhập địa chỉ AI Gateway của Tổ chức rồi bấm **Kết nối** (mục 2.4), sau đó đăng "
                                "nhập bằng PassCode như trên Windows; nút **Cỡ chữ**, **Cỡ hiển thị** dùng như mục trên. Ứng "
                                "dụng dùng camera của máy khi quét khuôn mặt, gọi thoại, video. Bản thử nghiệm chưa được ký "
                                "số; máy Linux cũ hơn Ubuntu 22.04 (glibc dưới 2.35) không chạy được.")

    p = para_with(doc, "Gỡ trên Android: chạm và giữ biểu tượng ứng dụng")
    doc.para_after(p, p, "Gỡ trên Linux: **sudo apt remove i-thunder-ai-workspace** (gói .deb), hoặc xóa tệp AppImage. Cập "
                         "nhật gói .deb: chạy lại lệnh cài với tệp mới.")

    # ---- 12.1
    t = doc.table("iPad, máy Mac chưa phát hành (đang build thử): dùng máy Windows")
    r = doc.find_row(t, "iPad, máy Mac chưa phát hành (đang build thử): dùng máy Windows")
    doc.set_cell(t, r, 1, "Tổ chức của bạn đã đóng bản Web. Tải Desktop App (khuyến nghị; máy Linux: bản thử nghiệm) hoặc "
                          "Mobile App ngay trên trang đó hoặc ở trang phát hành, cài theo mục 2.8, rồi nhập địa chỉ AI Gateway "
                          "hiện trên trang (nút Sao chép). Ứng dụng cho iPhone, iPad, máy Mac chưa phát hành (đang build "
                          "thử): dùng máy Windows 11, máy Linux hoặc điện thoại Android, hoặc liên hệ Quản trị viên.")

    # ---- Thuật ngữ
    t = doc.table("Bản AI Workspace cài trên máy tính Windows hoặc điện thoại Android")
    r = doc.find_row(t, "Bản AI Workspace cài trên máy tính Windows hoặc điện thoại Android")
    doc.set_cell(t, r, 1, "Bản AI Workspace cài trên máy tính Windows, Linux hoặc điện thoại Android, kết nối AI Gateway của "
                          "Tổ chức.")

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
