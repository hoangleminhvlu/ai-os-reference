# -*- coding: utf-8 -*-
"""TL1 0.48, TL2 0.43 (28/12/2026): Xác thực FaceID bằng Liveness theo từng người dùng, bước há miệng thay nhắm mắt, Liveness khi đăng ký
khuôn mặt / thiết bị mới trên ứng dụng. Nhãn ĐANG PHÁT TRIỂN: mã đã hợp nhất (iThunder-AI-OS 153f99d, iThunder-AI-OS-EDU 6bc7360,
ai-workspace 8a942d4), chưa triển khai, ứng dụng chưa phát hành. Các Tổ chức vẫn chạy quy trình cũ nên giữ nguyên mô tả cũ.
Đầu vào: thư mục chứa hai tệp .docx bản trước (ĐÃ điền mục lục). Đầu ra: <thư mục ra>/<tên>.src.docx, sau đó chạy build_toc.py TL1 TL2.
    python update_liveness_20261228.py <thư mục bản trước> <thư mục ra>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import update_aitech_20261222 as base  # noqa: E402
from docx.table import Table  # noqa: E402
from doc_versioning import blank_para, new_section  # noqa: E402
from docedit import qn  # noqa: E402
from update_aitech_20261222 import T1, T2, fix  # noqa: E402

DATE = "28/12/2026"
base.DATE = DATE
DEV = "[[ĐANG PHÁT TRIỂN]]"
NAME = "Xác thực FaceID bằng Liveness"


def table_with(doc, needle):
    hits = [t for t in doc.body.iter(qn("w:tbl")) if any(needle in doc.text_of(tr) for tr in t.findall(qn("w:tr")))]
    if len(hits) != 1:
        raise SystemExit(f"'{needle[:60]}' thấy {len(hits)} bảng")
    return Table(hits[0], doc.d)


def row_after(doc, needle, *rows):
    """Thêm hàng ngay sau hàng chứa needle, theo định dạng của hàng đó."""
    t = table_with(doc, needle)
    for values in reversed(rows):
        i = doc.find_row(t, needle)
        doc.add_row(t, values, like=i, after=i)


def block(doc, anchor, para_tpl, lead, bullet_tpl, bullets):
    """Đoạn dẫn và các gạch đầu dòng sau anchor. Trả phần tử cuối."""
    para_tpl, bullet_tpl = doc.find(para_tpl, "p"), doc.find(bullet_tpl, "p")
    el = doc.para_after(anchor, para_tpl, lead)
    for b in bullets:
        el = doc.para_after(el, bullet_tpl, b)
    return el


def tl1(src, dst):
    doc = base.start(src, "0.48", "0.47", f"{NAME}, bước há miệng khi quét FaceID, chưa triển khai")
    fix(doc, "AI Platform nhánh main ngày 09/12/2026, đã triển khai tại AI-TECH Center",
        ("ứng dụng iOS, iPadOS, macOS đang build thử, chưa phát hành",
         f"{NAME} theo người dùng và bước há miệng cần AI Platform nhánh main ngày {DATE} (chưa triển khai) và AI Workspace nhánh main "
         f"ngày {DATE} (ứng dụng chưa phát hành, bản Web chưa triển khai); ứng dụng iOS, iPadOS, macOS đang build thử, chưa phát hành"))

    # ---- 2.5
    tpl_p, tpl_b = "PassTime là khoảng thời gian được miễn quét khuôn mặt", "Đăng nhập: trong thời hạn tin cậy, bạn chỉ nhập PassCode"
    anchor = doc.find(tpl_p, "p").getprevious()
    block(doc, anchor, tpl_p,
          f"**Kiểm tra người thật (Liveness) bản mới** {DEV}. Khi Tổ chức cập nhật AI Platform (nhánh main ngày {DATE}, chưa triển khai), "
          "cách quét khuôn mặt thay đổi như sau:", tpl_b,
          ["**Há miệng thay cho nhắm mắt:** mỗi lượt có hai bước, theo thứ tự ngẫu nhiên: há miệng và quay mặt sang trái hoặc sang phải. "
           "Khi được nhắc, nhìn thẳng, há miệng to và giữ tới khi có dòng chữ nhắc ngậm miệng lại. Trong lúc đó giữ khuôn mặt trong khung "
           "tròn, không che mặt; khuôn mặt ra khỏi khung thì phải làm lại từ đầu.",
           "**Trên ứng dụng:** đăng ký khuôn mặt lần đầu và đăng ký thiết bị mới phải làm các bước này một lượt, rồi mới nhập mã xác nhận gửi "
           "qua Email. Thiết bị đã đăng ký vẫn chỉ cần nhìn thẳng.",
           "**Khi Quản trị viên yêu cầu:** Quản trị viên có thể bật Liveness cho từng người, khi cần xác minh đúng chính chủ đang dùng tài "
           "khoản. Lúc bật, mọi phiên đang mở của bạn kết thúc ngay. Từ đó, lần đăng nhập nào cũng phải quét khuôn mặt và làm đủ các bước, "
           "trên cả bản Web và ứng dụng; PassTime và thiết bị tin cậy tạm thời không áp dụng."])

    # ---- 9.1
    el = doc.find("Hồ sơ cá nhân, mục Ảnh FaceID trong hồ sơ: đã chọn các ảnh chưa đạt để xóa", "p")
    doc.para_after(el, "Điện thoại đang được tin cậy (mục 2.5) có nhãn Tin cậy đến",
                   f"**Yêu cầu Liveness** {DEV}. Khi Quản trị viên bật {NAME} cho bạn (mục 2.5), mục Ảnh FaceID trong hồ sơ hiện thông báo. Bạn "
                   "không tự tắt được: hãy liên hệ Quản trị viên của Tổ chức.")

    # ---- 12.1, 12.2
    row_after(doc, "Điện thoại không còn hỏi quét khuôn mặt?",
              ["Vì sao lần đăng nhập nào cũng phải quay mặt, há miệng?",
               f"Quản trị viên đã bật {NAME} cho tài khoản của bạn (đang phát triển, chưa triển khai). PassTime và thiết bị tin cậy tạm thời "
               "không áp dụng (mục 2.5). Cần trao đổi thêm thì liên hệ Quản trị viên."])
    row_after(doc, "Khuôn mặt thay đổi đột ngột. Hãy làm lại từ đầu",
              ["Khuôn mặt bị che hoặc ra khỏi khung khi há miệng. Hãy làm lại từ đầu...",
               "Hệ thống không thấy rõ khuôn mặt trong khoảng một giây ở bước há miệng (bản mới, chưa triển khai).",
               "Đến nơi đủ sáng, giữ yên máy và khuôn mặt trong khung tròn, không đưa tay che miệng."],
              ["Quản trị viên đã kết thúc phiên làm việc này. Hãy đăng nhập lại và xác thực FaceID.",
               f"Quản trị viên vừa bật {NAME} cho bạn, hoặc tài khoản đã bị thu hồi (bản mới, chưa triển khai).",
               "Đăng nhập lại và làm theo các bước quét khuôn mặt. Nếu không đăng nhập được, liên hệ Quản trị viên."])

    # ---- Phụ lục C, C.2, D
    n = "Số ngày do kỹ sư vận hành đặt bằng biến TRUSTED_DEVICE_DAYS"
    doc.para_after(doc.find(n, "p"), n,
                   f"**{NAME} theo người dùng** {DEV} (cần AI Platform và AI Workspace nhánh main ngày {DATE}, chưa triển khai). Dùng khi nghi một "
                   "người cho mượn tài khoản hoặc dùng ảnh để quét khuôn mặt. Trong Quản trị Định danh, mở hồ sơ chi tiết của người dùng, mục Ảnh "
                   "FaceID trong hồ sơ, bấm **Bật Liveness** và nhập lại PassCode. Mọi phiên đang mở của người đó bị ngắt ngay (việc chưa lưu có "
                   "thể mất), mọi điện thoại của họ bị bỏ tin cậy, và lần đăng nhập nào cũng phải qua kiểm tra người thật. Khi đã tin tưởng, bấm "
                   "**Đã tin tưởng, tắt Liveness**. Bạn không tự tắt cho chính mình được: nhờ Quản trị viên khác. Bật và tắt đều được ghi nhật ký.")
    row_after(doc, "Người dùng mất máy tính, điện thoại đã đăng ký",
              ["Nghi người dùng cho mượn tài khoản, hoặc dùng ảnh để quét khuôn mặt",
               "Hồ sơ chi tiết, mục Ảnh FaceID trong hồ sơ: xem và xóa ảnh không đúng người, rồi bấm Bật Liveness (đang phát triển, chưa triển "
               "khai). Nếu mẫu khuôn mặt là của người khác: Xóa FaceID và Cấp lại PassCode cùng lúc."])
    fix(doc, "yêu cầu quay mặt, nhắm mắt theo hướng dẫn ngẫu nhiên",
        ("quay mặt, nhắm mắt theo hướng dẫn", "quay mặt, nhắm mắt (bản mới: há miệng, mục 2.5) theo hướng dẫn"))

    new_section(doc, "Những điểm mới trong bản 0.47", "Những điểm mới trong bản 0.48",
                f"Quét khuôn mặt có kiểm tra người thật bản mới {DEV}: mã đã hoàn thành ngày {DATE}, chưa triển khai tại Tổ chức nào. Cho tới khi Tổ "
                "chức thông báo cập nhật, cách quét khuôn mặt vẫn như trước:",
                "So với bản 0.40, AI Workspace 6.12.21",
                "Tải tài liệu lên Kho trên điện thoại: nút kẹp giấy ở khung AI",
                [("Bước há miệng thay cho nhắm mắt; đăng ký khuôn mặt, thiết bị mới trên ứng dụng phải qua kiểm tra người thật", "2.5"),
                 (f"Quản trị viên bật, tắt {NAME} cho từng người dùng", "2.5, 9.1, Phụ lục C, C.2"),
                 ("Câu hỏi và thông báo mới khi quét khuôn mặt", "12.1, 12.2")])
    doc.save(dst)
    return doc


def tl2(src, dst):
    doc = base.start(src, "0.43", "0.42", f"{NAME} theo người dùng, thử thách há miệng, chưa triển khai")
    n = "Nhánh main iThunder-AI-OS 7fd05e2 (thiết bị tin cậy, PR #18"
    fix(doc, n, ("bản Web giữ 6.12.21 (mục 7.5, 9.4)",
                 f"bản Web giữ 6.12.21 (mục 7.5, 9.4). {NAME} theo người dùng: iThunder-AI-OS 153f99d (PR #22, #23, #24), iThunder-AI-OS-EDU 6bc7360 "
                 f"(PR #12, #13, #14), ai-workspace 8a942d4 (PR #52), nhánh main ngày {DATE}, mô tả ở mục 8.3, chưa triển khai"))

    # ---- 6.6
    el = doc.find("Thiết bị FaceID ghi self.faceid.device.request (gửi mã)", "p")
    doc.para_after(el, el, f"{DEV} Bật, tắt {NAME} cho người dùng ghi user.faceid.liveness.require / user.faceid.liveness.relax, kèm giá trị trước "
                           "và sau (mục 8.3).")

    # ---- 8.3
    row_after(doc, "off (mặc định): ứng dụng có khóa thiết bị không cần kiểm tra người thật",
              ["FACEID_ENROLL_LIVENESS",
               f"on (mặc định): ứng dụng phải kiểm tra người thật khi đăng ký khuôn mặt lần đầu và đăng ký thiết bị mới; off: một khung nhìn thẳng "
               f"là đủ (từ bản {DATE}, chưa triển khai)"])
    row_after(doc, "Độ quay đầu cần đạt (0,12); độ lệch đầu mũi",
              ["FACEID_MOUTH_DELTA, FACEID_MOUTH_GAP",
               "Độ mở miệng cần tăng so với lúc nhìn thẳng (0,15); số giây tối đa không thấy rõ khuôn mặt ở bước há miệng (1,5) "
               f"(từ bản {DATE}, chưa triển khai)"])
    fix(doc, "Độ quay đầu cần đạt (0,12); độ lệch đầu mũi",
        ("không nên dưới 0,12)", f"không nên dưới 0,12). Từ bản {DATE}: mặc định 0,15 và 0,25"))
    el = doc.find("Vận hành: trên ứng dụng, bảo vệ dựa vào PassCode", "p")
    block(doc, el, "Vận hành: trên ứng dụng, bảo vệ dựa vào PassCode",
          f"{DEV} **{NAME} theo người dùng** (iThunder-AI-OS PR #22, #23, #24; iThunder-AI-OS-EDU PR #12, #13, #14; ai-workspace PR #52; nhánh main "
          f"ngày {DATE}, chưa triển khai). Thay đổi so với phần trên:",
          "Quản lý thiết bị: người dùng (Hồ sơ của tôi) và Quản trị viên",
          ["Thử thách: há miệng rồi ngậm lại (OPEN_MOUTH) thay cho nhắm mắt. Mỗi lượt luôn có há miệng, các bước còn lại là quay trái hoặc quay "
           "phải chọn ngẫu nhiên, thứ tự ngẫu nhiên; FACEID_LIVENESS_STEPS vẫn là 2. Khuôn mặt không thấy rõ quá lâu ở bước há miệng thì làm "
           "lại từ đầu (FACE_SWITCHED).",
           "Đăng ký trên ứng dụng: khuôn mặt lần đầu và thiết bị mới phải qua kiểm tra người thật rồi mới gửi mã Email. Khuôn mặt đã kiểm tra "
           "được giữ trong bộ nhớ tối đa 10 phút chờ mã; nhập đúng mã thì chỉ cần một khung nhìn thẳng khớp.",
           "Bắt buộc theo người dùng (identity/face_policy.py, bảng iAIP_faceid_policy): Quản trị viên có quyền identity.security.reset bật, tắt "
           "trong hồ sơ người dùng, mục Ảnh FaceID trong hồ sơ, cần step-up; không tự tắt cho chính mình. Khi bật, mọi lần quét trên Web và ứng "
           "dụng đều phải kiểm tra người thật, PassTime và thiết bị tin cậy không có tác dụng, kể cả khi FACEID_LIVENESS=off. Không đọc được "
           "CSDL thì coi như bắt buộc.",
           "Ngắt phiên: bật yêu cầu này hoặc thu hồi tài khoản thì mọi JWT cấp trước đó bị từ chối (HTTP 401), kênh /ws/comm đóng với mã 4401; "
           "tắt yêu cầu không làm phiên cũ dùng lại được. AI Platform khác dùng chung CSDL nhận thay đổi trong tối đa 15 giây. Khóa Trợ lý AI "
           "lập trình (Bản Giáo dục) không phải phiên đăng nhập, thu hồi riêng.",
           f"Kết quả thử ngày {DATE} trên máy phát triển, camera thật, một người: khuôn mặt thật vào được cả 3 lượt; 6 lượt dùng ảnh tĩnh đều bị "
           "chặn. Chưa thử với nhiều người, điện thoại thật và máy chủ thật: nên triển khai cho một nhóm nhỏ trước."])

    # ---- 9.4
    box = doc.find("Cập nhật đêm 24 rạng sáng 25/12/2026 tại cả 9 Tổ chức", "tbl")
    doc.note_after(box.getnext(), "Lưu ý",
                   f"Nâng cấp lên bản ngày {DATE} ({NAME} theo người dùng; chưa triển khai tại Tổ chức nào): gói AI Platform dùng chung cho Bản Doanh "
                   "nghiệp (iThunder-AI-OS 153f99d, 18 tệp) và gói riêng cho Bản Giáo dục (iThunder-AI-OS-EDU 6bc7360, 37 tệp), rồi gói Web "
                   "(ai-workspace 8a942d4); cùng cách dùng check / apply / rollback, ORGID bắt buộc, không sửa .env. AI Platform tự tạo bảng "
                   "iAIP_faceid_policy. Có tác dụng ngay sau khi cập nhật, kể cả khi chưa bật cho ai: đăng ký khuôn mặt, thiết bị mới trên ứng dụng "
                   "phải qua kiểm tra người thật. Dịch vụ chạy cổng khác 8088 phải có AIP_PORT đúng cổng trong .env, nếu không check dừng. Máy chủ "
                   "đã đặt riêng các biến FACEID_* thì giá trị đó được giữ. Đã thử check, apply, rollback trên máy phát triển.",
                   blank_template=blank_para(doc))

    # ---- 11.1, 11.3
    row_after(doc, "tests/faceid_devices/test_devices_db.py",
              ["tests/identity/test_16, test_18, test_20, test_23, test_25",
               f"Đạt ({DATE}, cả hai kho AI Platform): thử thách há miệng, đăng ký trên ứng dụng, thiết bị tin cậy, bắt buộc Liveness theo người "
               "dùng, ngắt phiên", "OpenLDAP giả lập"])
    row_after(doc, "Người dùng thật không qua bước quay mặt",
              ["Người dùng thật hay phải làm lại ở bước há miệng (bản mới)",
               "Thiếu sáng, tay hoặc máy rung, máy chủ xử lý khung chậm",
               "Nhắc người dùng giữ yên, đủ sáng; máy chủ chậm thì tăng FACEID_MOUTH_GAP (ví dụ 2,5), khởi động lại"],
              ["Người dùng bị đăng xuất và lần nào cũng phải kiểm tra người thật (bản mới)",
               f"Quản trị viên đã bật {NAME}, hoặc AI Platform không đọc được bảng iAIP_faceid_policy",
               "Xem hồ sơ người dùng và Nhật ký (user.faceid.liveness.require); kiểm tra PostgreSQL và nhật ký [FaceID Policy]"])

    # ---- A.3, B, C
    row_after(doc, "GET /users/{uid}/faceid/photos; POST /users/{uid}/faceid/photos/delete",
              ["PUT /users/{uid}/faceid/liveness {required} (mục 8.3, chưa triển khai)", "security.reset", "Có"])
    row_after(doc, "Khóa công khai của thiết bị FaceID theo Tổ chức, người dùng",
              ["iAIP_faceid_policy", "Yêu cầu Liveness theo Tổ chức, người dùng; người đặt, thời điểm, mốc ngắt phiên (mục 8.3, chưa triển khai)",
               "mã nguồn"])
    fix(doc, "FACEID_NUM_JITTERS, FACEID_MAX_TEMPLATES, FACEID_YAW_DELTA, FACEID_PARALLAX_DELTA (mục 8.3)",
        ("FACEID_PARALLAX_DELTA (mục 8.3)",
         f"FACEID_PARALLAX_DELTA; từ bản {DATE}: FACEID_ENROLL_LIVENESS, FACEID_MOUTH_DELTA, FACEID_MOUTH_GAP (mục 8.3)"))

    new_section(doc, "Những điểm mới trong bản 0.42", "Những điểm mới trong bản 0.43",
                f"{NAME} theo người dùng {DEV} (iThunder-AI-OS 153f99d, iThunder-AI-OS-EDU 6bc7360, ai-workspace 8a942d4). Mã đã hợp nhất ngày {DATE}, gói "
                "triển khai đã chuẩn bị, chưa triển khai tại Tổ chức nào:",
                "Giao diện AI Workspace 6.12.11 được sắp xếp lại",
                "Metadata từng tệp theo mẫu (Dublin Core, Công văn đến / đi",
                [("Bắt buộc Liveness theo người dùng, ngắt phiên đang mở; thử thách há miệng; đăng ký trên ứng dụng phải qua kiểm tra người thật",
                  "8.3, 6.6, A.3, B"),
                 ("Biến FACEID_ENROLL_LIVENESS, FACEID_MOUTH_DELTA, FACEID_MOUTH_GAP; ngưỡng quay mặt mặc định mới", "8.3, Phụ lục C"),
                 ("Gói triển khai, kiểm thử, xử lý sự cố", "9.4, 11.1, 11.3")])
    doc.save(dst)
    return doc


if __name__ == "__main__":
    src, out = sys.argv[1:3]
    os.makedirs(out, exist_ok=True)
    for f, name in ((tl1, T1), (tl2, T2)):
        d = f(os.path.join(src, name), os.path.join(out, name[:-5] + ".src.docx"))
        print(f.__name__, len(d.changes), "thay đổi")
