# -*- coding: utf-8 -*-
"""TL3 bản 0.14 (13/12/2026): ứng dụng iThunder AI Workspace EDU 6.12.13 (Windows, Android, Linux) đã phát hành ngày
13/12/2026 tại kho Public ai-workspace-edu-releases (Release v6.12.13; ai-workspace-edu PR #3, main 34a7d82, tag v6.12.13).
Mỗi gói kèm TL1 0.36 và TL3 0.13.
- Trang bìa (Phiên bản tài liệu, Phiên bản phần mềm đối chiếu); hộp Lưu ý thứ hai chương 1; 1.4; 5.1 (bảng biến: EDITION
  mặc định edu ở kho Bản Giáo dục; đoạn tách kho đổi
  nhãn sang ĐÃ CÓ vì kho riêng và ứng dụng EDU đã có thật; bỏ lời khuyên WEB_APP=open khi chưa có ứng dụng).
Trợ lý AI lập trình (chương 6) và gói triển khai Bản Giáo dục giữ ĐANG PHÁT TRIỂN: chưa Tổ chức nào triển khai, bật.
Đầu vào: TL3 bản 0.13 ĐÃ điền mục lục. Đầu ra: bản 0.14 chưa điền mục lục ở <thư mục ra>/<tên>.src.docx, sau đó chép vào
_tools/toc_work/ và chạy build_toc.py TL3.
    python update_tl3_v014.py <TL3_v013.docx> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docedit import Doc, qn  # noqa: E402
from doc_versioning import flip_label, unfill_toc  # noqa: E402

T3 = "iThunder_AI_OS_TL3_Huong_dan_Ban_Giao_duc.docx"
DATE = "13/12/2026"
REL = "https://github.com/hoangleminhvlu/ai-workspace-edu-releases"


def para_with(doc, needle):
    hits = [p for p in doc.body.iter(qn("w:p")) if needle in doc.text_of(p)]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} đoạn")
    return hits[0]


def tl3(src, dst):
    doc = Doc(src)
    unfill_toc(doc)
    t = doc.d.tables[0]
    doc.set_cell(t, doc.find_row(t, "Phiên bản tài liệu"), 1,
                 f"0.14, bản dự thảo ngày {DATE} (cập nhật bản 0.13: ứng dụng iThunder AI Workspace EDU 6.12.13 đã phát hành)")
    r = doc.find_row(t, "Phiên bản phần mềm đối chiếu")
    doc.replace_in(t.rows[r]._tr, "ứng dụng iThunder AI Workspace EDU chưa phát hành;",
                   f"ứng dụng iThunder AI Workspace EDU 6.12.13 (Windows, Android, Linux) phát hành ngày {DATE} (AI Workspace "
                   "34a7d82, tag v6.12.13);")

    box = doc.find("Bản Giáo dục đã triển khai dùng thử tại AI Gateway của Khoa Công nghệ Thông tin", "tbl")
    doc.replace_in(box, f"đang chuẩn bị, sẽ phát hành tại {REL} và cài song song được với ứng dụng hiện hành.",
                   f"đã phát hành bản đầu tiên 6.12.13 cho Windows, Android, Linux ngày {DATE} tại {REL}, cài song song được "
                   "với ứng dụng hiện hành; ứng dụng hiện hành vẫn dùng được với Bản Giáo dục.")

    p = para_with(doc, "Mục Lớp Học phần có trên ứng dụng Windows, Android từ bản 6.12.8")
    doc.replace_in(p, "Ứng dụng cho iPhone, iPad, máy Mac đang build thử, chưa phát hành.",
                   f"Ứng dụng iThunder AI Workspace EDU 6.12.13 (Windows, Android, Linux, phát hành ngày {DATE}) cũng có mục "
                   "này. Ứng dụng cho iPhone, iPad, máy Mac đang build thử, chưa phát hành.")

    needle = f"Ngày {DATE}, bản 6.12.11 đóng băng"
    flip_label(doc, needle)
    p = para_with(doc, needle)
    doc.replace_in(p, "cài song song với ứng dụng 6.12.x; bản phát hành đăng tại",
                   f"cài song song với ứng dụng 6.12.x; bản đầu tiên 6.12.13 (Windows, Android, Linux; versionCode 61213; APK "
                   "ký cùng chứng thư với ứng dụng 6.12.x; mỗi gói kèm TL1 và TL3) phát hành ngày {DATE} tại".replace(
                       "{DATE}", DATE))

    t = doc.table("EDU_ADMIN_ROLES, EDU_READ_ROLES")
    r = doc.find_row(t, "EDITION=edu")
    doc.replace_in(t.rows[r]._tr, "Bật Bản Giáo dục (mặc định enterprise)",
                   f"Bật Bản Giáo dục (kho mã nguồn Bản Giáo dục từ {DATE}: mặc định edu; bản 6.12.x: mặc định enterprise)")

    p = para_with(doc, "Gói triển khai Bản Giáo dục (")
    doc.replace_in(p, f"Chạy gói AI Platform trước. Khi trang phát hành {REL} chưa có bản nào, nên chạy gói Web với WEB_APP=open "
                      "để người dùng vẫn vào được bản Web.",
                   "Chạy gói AI Platform trước. Khi bản Web đóng (mặc định), trang giới thiệu dẫn người dùng tới ứng dụng "
                   "iThunder AI Workspace EDU.")

    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    d = tl3(src, os.path.join(out, T3[:-5] + ".src.docx"))
    print("tl3", len(d.changes), "thay đổi")
    for c in d.changes:
        if c != "-":
            print("  -", c)
