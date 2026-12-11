# -*- coding: utf-8 -*-
"""Hình 2 của TL1 từ bản 0.35: sơ đồ hai vùng của màn hình AI Workspace (thanh bên phải tạm ẩn, Kho Dữ liệu là trang riêng).
    python draw_zones_v035.py <ảnh ra.png>"""
import sys
from PIL import Image, ImageDraw, ImageFont

F = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
FB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
W, H = 2000, 1120
NAVY, TEAL, GREY, LINE, PANEL = "#1b3a5c", "#0f766e", "#6b7280", "#9ca3af", "#f3f4f6"
img = Image.new("RGB", (W, H), "white")
d = ImageDraw.Draw(img)
f_t, f_b, f_c, f_big = ImageFont.truetype(FB, 28), ImageFont.truetype(FB, 23), ImageFont.truetype(F, 22), ImageFont.truetype(F, 25)


def box(xy, fill="white", outline=LINE, w=2, r=14):
    d.rounded_rectangle(xy, r, fill=fill, outline=outline, width=w)


def text(cx, cy, lines, font=f_c, fill="#1f2937", gap=12):
    hs = [d.textbbox((0, 0), s, font=font)[3] for s in lines]
    y = cy - (sum(hs) + gap * (len(lines) - 1)) / 2
    for s, h in zip(lines, hs):
        d.text((cx, y), s, font=font, fill=fill, anchor="ma")
        y += h + gap


d.rounded_rectangle((22, 22, W - 22, H - 22), 8, outline=NAVY, width=4)
# ① Thanh bên trái
L = (46, 46, 610, H - 46)
box(L, PANEL)
d.text(((L[0] + L[2]) / 2, 60), "① Thanh bên trái", font=f_t, fill=NAVY, anchor="ma")
items = [
    ("Thông tin của bạn (dưới Logo)", ["Họ tên, Mã ID, Vai trò", "Đăng xuất"]),
    ("CHỨC NĂNG", ["Trao đổi trực tuyến, Lịch sử Làm việc,", "Giám sát Hệ thống"]),
    ("KHO TRI THỨC", ["Kho Cá nhân, danh sách Kho,", "Kho Dữ liệu, Mở phân vùng Public"]),
    ("ĐỊNH DANH", ["Quản trị Định danh (có quyền)", "hoặc Hồ sơ cá nhân"]),
    ("Cuối thanh (ứng dụng)", ["Cỡ chữ, Cỡ hiển thị"]),
]
top, bottom, gap = 112, H - 66, 18
h = (bottom - top - gap * (len(items) - 1)) / len(items)
for i, (title, lines) in enumerate(items):
    y0 = top + i * (h + gap)
    box((66, y0, L[2] - 20, y0 + h))
    text((66 + L[2] - 20) / 2, y0 + h / 2, [title] + lines, gap=10)
# ② Khung làm việc
M = (634, 46, W - 46, H - 46)
box(M)
d.text(((M[0] + M[2]) / 2, 60), "② Khung làm việc AI Chat/Work", font=f_t, fill=TEAL, anchor="ma")
box((658, 112, M[2] - 24, 200), "#e6f4f1", TEAL)
text((658 + M[2] - 24) / 2, 156, ["Tổ chức · Kho Tri thức đang dùng · Nút sáng/tối · Danh sách chọn mô hình AI"], f_big)
box((658, 220, M[2] - 24, 880))
text((658 + M[2] - 24) / 2, 550, ["Thẻ thông tin Kho (Mở Kho Dữ liệu, Chọn Kho Tri thức khác)", "", "Nội dung hội thoại",
                                  "Câu hỏi của bạn và câu trả lời của iThunder AI", "",
                                  "Kho Dữ liệu, Lịch sử Làm việc, Trao đổi trực tuyến... mở thành trang đầy đủ"],
     f_big, GREY, gap=16)
box((658, 900, M[2] - 24, H - 66), "#e6f4f1", TEAL)
text((658 + M[2] - 24) / 2, (900 + H - 66) / 2, ["Ô nhập câu hỏi · Nút kẹp giấy đính kèm · Nút gửi",
                                                 "Enter để gửi, Shift+Enter để xuống hàng, gõ / để dùng lệnh nhanh"], f_big)
img.save(sys.argv[1])
