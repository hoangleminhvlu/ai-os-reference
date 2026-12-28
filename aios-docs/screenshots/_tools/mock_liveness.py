# -*- coding: utf-8 -*-
"""AI Gateway giả lập (mock_docs.py, cổng 8098) thêm phần Xác thực FaceID bằng Liveness theo người dùng: router Định danh THẬT, yêu cầu
Liveness và thiết bị trong bộ nhớ (không dùng PostgreSQL), ảnh khuôn mặt là hình vẽ minh họa. uid 1101 đăng nhập để chụp Hồ sơ của tôi."""
import base64
import io
import os
import runpy
import sys
from datetime import datetime, timezone

sys.path.insert(0, "/home/local/ai-platform")
from PIL import Image, ImageDraw, ImageFilter  # noqa: E402
from identity import devices, face_photos, face_policy, trusted  # noqa: E402


class Policy:
    rows = {}

    def get(self, uid):
        return self.rows.get(str(uid), {"required": False, "updated_by": "", "updated_at": None})

    def set(self, uid, required, by):
        self.rows[str(uid)] = {"required": bool(required), "updated_by": str(by), "updated_at": datetime.now(timezone.utc).isoformat()}

    def sessions_after(self, uid):
        return 0.0


class Devices:
    def list(self, uid):
        return []

    def untrust_user(self, uid):
        return 0


def face(skin, bg, blur=0):
    im = Image.new("RGB", (240, 240), bg)
    d = ImageDraw.Draw(im)
    d.ellipse((52, 36, 188, 206), fill=skin)
    for x in (92, 148):
        d.ellipse((x - 8, 92, x + 8, 108), fill=(40, 40, 40))
    d.arc((90, 130, 150, 164), 20, 160, fill=(165, 60, 60), width=4)
    buf = io.BytesIO()
    im.filter(ImageFilter.GaussianBlur(blur)).save(buf, "JPEG", quality=88)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()


SAMPLES = [("good", [], 168, 142, 150, 0.83, face((222, 180, 148), (235, 235, 235))),
           ("good", [], 165, 118, 140, 0.83, face((214, 168, 138), (228, 222, 216))),
           ("low", ["Ảnh mờ"], 166, 9, 148, 0.81, face((222, 180, 148), (235, 235, 235), 5))]


def describe(photos, initials):
    items = [{"id": f"sample{i}", "index": i, "image": img, "bytes": 1, "width": 240, "height": 240, "faces": 1, "face_px": px, "sharpness": sh,
              "brightness": br, "consistency": c, "quality": q, "issues": iss} for i, (q, iss, px, sh, br, c, img) in enumerate(SAMPLES)]
    return {"photos": items, "photo_count": 3, "template_count": 3, "counts": {"good": 2, "low": 1, "unusable": 0}}


face_policy.store, devices.registry, face_photos.describe = Policy(), Devices(), describe
trusted.forget = lambda *a, **k: None
face_policy.store.set("1101", os.environ.get("MOCK_LIVENESS") == "on", "1001")
runpy.run_path(os.path.join(os.path.dirname(os.path.abspath(__file__)), "mock_docs.py"), run_name="__main__")
