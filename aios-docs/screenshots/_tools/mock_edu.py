# -*- coding: utf-8 -*-
"""
AI Gateway giả lập Bản Giáo dục (EDITION=edu) để chụp ảnh TL3 – DỮ LIỆU MẪU, không có dữ liệu thật:
router /api/edu/* THẬT của AI Platform, OpenLDAP giả lập (người dùng mẫu), Trao đổi trực tuyến trong bộ nhớ, máy chủ Lab giả
lập (EDU_DEVOPS_RUNNER=fake), chấm AI giả lập; danh mục / bài tập / thi / tốt nghiệp ghi vào PostgreSQL cục bộ với mã Tổ chức
tạm DOCS-EDU (xóa khi khởi động và khi dừng). Cổng 8098 (như mock_docs.py): dùng chung vite.docs.config.mjs.

    cd aios-docs/screenshots/_tools
    /usr/local/venv/bin/python3 mock_edu.py
    # Bearer = uidNumber: 1001 Quản trị đào tạo, 2001 GV, 2002 GV giám sát môn, 3001 SV, 3009 SV chưa đăng ký
    # Mặc định dùng mã ~/ai-platform-edu (đổi bằng DOCS_AIP); có agent_gateway thì thêm router /api/agent THẬT (khóa mẫu).
"""
import asyncio
import atexit
import io
import os
import sys
import tempfile
import textwrap
import time
from datetime import datetime, timedelta, timezone

AIP = os.environ.get("DOCS_AIP", "/home/local/ai-platform-edu")   # mã AI Platform Bản Giáo dục (iThunder-AI-OS-EDU)
ORG = "DOCS-EDU"
TMP = tempfile.mkdtemp(prefix="docs_edu_")
os.environ.update(ORGID=ORG, ORGNAME="Khoa Công nghệ Thông tin (mẫu)", EDITION="edu", CLOUDDIR=TMP, EDU_DEVOPS_RUNNER="fake",
                  AIP_DISABLE_SCHEDULERS="1", EDU_LEGACY_SYNC="true")
sys.path.insert(0, AIP)
sys.path.insert(0, os.path.join(AIP, "tests", "identity"))
os.chdir(AIP)

import mock_ldap as M  # noqa: E402  (đặt biến môi trường kiểm thử trước khi nạp config)
import config as Config  # noqa: E402

Config.ORGID, Config.ORGDIR, Config.CLOUDDIR = ORG, os.path.join(TMP, ORG), TMP
for k in ("ASSIGNMENT", "EXAM", "THESIS", "INTERN", "DEVOPS"):
    setattr(Config, f"EDU_{k}_DIR", os.path.join(TMP, ORG, "Edu", k.title()))
Config.EDU_ARCHIVE_DIR = os.path.join(TMP, ORG, "Edu", "AI-LMS")
Config.REDIS_URL = ""

from fastapi import FastAPI, Header, HTTPException  # noqa: E402
from fastapi.testclient import TestClient  # noqa: E402

from comm_gateway import store as S  # noqa: E402
from edu_lms import archive_router as XA, assign_router as AR, catalog as C, devops_router as DR, exam_router as XR  # noqa: E402
from edu_lms import grad_router as GR, legacy, migration as MG, provision as P, router as R  # noqa: E402
from edu_lms import enroll as E  # noqa: E402
from identity import ldap_repo  # noqa: E402

M.install()
S.store = S.MemoryCommStore()
ldap_repo.forget_owner()

DS, ML, SE, GRC = "71ITDS30203", "71ITAI40103", "71ITSE30303", "71ITGR40106"
L1, LAB1, LAB2, L2 = f"261_{DS}_01", f"261_{DS}_0101", f"261_{DS}_0102", f"261_{DS}_02"
M1, S1, G1 = f"261_{ML}_01", f"261_{SE}_01", f"261_{GRC}_01"

# ---------------------------------------------------------------- người dùng mẫu (tên mẫu, không phải người thật)
PEOPLE = {
    "1001": ("Nguyễn Văn An", "admin", "AD001", None),
    "2001": ("Lê Thị Hồng Nhung", "active", "GV012", [f"{DS}:261-01:00", f"{DS}:261-01:01", f"{DS}:261-01:02", f"{GRC}:261-01:00"]),
    "2002": ("Trần Minh Khoa", "active", "GV011", [f"{DS}:261-GV:00", f"{DS}:261-02:00", f"{ML}:261-01:00", f"{GRC}:261-GV:00"]),
    "2003": ("Phạm Quốc Bảo", "active", "GV013", [f"{SE}:261-01:00"]),
}
STUDENTS = ["Đỗ Gia Huy", "Ngô Thảo Vy", "Huỳnh Minh Tuấn", "Bùi Ngọc Anh", "Vũ Đức Thịnh", "Lý Khánh Linh", "Mai Hoàng Phúc",
            "Trương Bảo Châu", "Đặng Quang Vinh", "Phan Thu Hà", "Hồ Nhật Nam", "Cao Mỹ Duyên"]
for i, name in enumerate(STUDENTS, 1):
    uid = str(3000 + i)
    if i <= 4:
        proj = [f"{DS}:261-01:00", f"{DS}:261-01:0{1 + i % 2}", f"{SE}:261-01:00", f"{GRC}:261-01:00"]
    elif i <= 8:
        proj = [f"{DS}:261-02:00", f"{ML}:261-01:00"]
    else:
        proj = []
    PEOPLE[uid] = (name, "shared", f"SV28{i:03d}", proj)
UNIT = {"shared": "K28"}


def seed_ldap():
    M.add_org(ORG, "Khoa Công nghệ Thông tin (mẫu)")
    for uid, (name, role, owner, proj) in PEOPLE.items():
        ou = [f"{ORG}:{role}" + (":K28" if role == "shared" else "")]
        attrs = {"iDAccountOwnerID": owner, "iDAccountStatus": str(100000 + int(uid)),
                 "mailForwardingAddress": [f"{owner.lower()}@khoa-cntt.example.edu.vn"]}
        if proj:
            attrs["iDAccountProject"] = proj
        M.add(int(uid), ou, name, **attrs)


LMS = {
    "Courses.py": f'''
        CREDITS = {{"71K28CNTT": "126:6:24"}}
        COURSES = {{
            "{DS}": "Khoa học dữ liệu:3.0:Bắt buộc - Chuyên ngành",
            "{ML}": "Học máy:3.0:Bắt buộc - Chuyên ngành",
            "{SE}": "Kiểm thử phần mềm:3.0:Tự chọn",
            "{GRC}": "Đồ án tốt nghiệp:6.0:Tốt nghiệp",
        }}
        K28IT_COURSES = ["{DS}", "{ML}", "{SE}", "{GRC}"]
        AIPROMPTS = {{"{DS}": "Môn Khoa học dữ liệu: chấm theo yêu cầu đề, ưu tiên mã chạy đúng và giải thích rõ."}}
    ''',
    "config_loader.py": '''
        TERM_LIST = ["261", "253", "252"]
        YEAR_LIST = ["71K28CNTT", "71K29CNTT"]
    ''',
    "Classes_HK261.py": f'''
        HK261_Courses = {{"261_{DS}": "K28,K29:30,20,20,30", "261_{ML}": "K28:30,20,20,30", "261_{SE}": "K28,K29:30,20,20,30",
                          "261_{GRC}": "K28:0,0,0,100"}}
        HK261_Classes = {{
            "{L1}": "T3:07h00-09h25:CS3.F.02.01:36/2026-52/2026",
            "{LAB1}": "T6:13h00-15h25:CS2.A.04.08:36/2026-52/2026",
            "{LAB2}": "T6:15h35-18h00:CS2.A.04.08:36/2026-52/2026",
            "{L2}": "T4:09h35-12h00:CS3.F.11.08:36/2026-52/2026",
            "{M1}": "T2:13h00-15h25:CS3.G.08.01:36/2026-52/2026",
            "{S1}": "T5:07h00-09h25:CS3.F.04.02:36/2026-52/2026",
            "{G1}": "T7:07h00-11h30:CS3.G.08.23:36/2026-52/2026",
        }}
    ''',
}


def seed_catalog():
    with tempfile.TemporaryDirectory() as root:
        for name, body in LMS.items():
            with open(os.path.join(root, name), "w", encoding="utf-8") as f:
                f.write(textwrap.dedent(body))
        bundle, _ = legacy.build_bundle(root, current_term="261")
    C.catalog.upsert_bundle(bundle)
    P.provision_terms(["261"], apply=True)
    P.import_legacy(["261"], apply=True)
    now = datetime.now(timezone.utc)
    C.catalog.update_term("261", {"reg_start": now - timedelta(days=2), "reg_end": now + timedelta(days=5)})
    for code, cap in ((L1, 40), (LAB1, 20), (LAB2, 20), (L2, 40), (M1, 45), (S1, 35), (G1, 30)):
        C.catalog.update_class(code, {"capacity": cap})


def cleanup():
    with E._connect() as conn, conn.cursor() as cur:
        cur.execute("SELECT table_name FROM information_schema.columns WHERE column_name = 'org_id' AND table_name LIKE 'iaip_edu_%%'")
        tables = [r[0] for r in cur.fetchall()]
        cur.execute("SELECT table_name FROM information_schema.tables WHERE table_name = 'iaip_edu_council_marks'")
        if cur.fetchone():
            cur.execute("DELETE FROM iAIP_edu_council_marks WHERE thesis_id IN (SELECT id FROM iAIP_edu_theses WHERE org_id = %s)", (ORG,))
        for _ in range(3):   # bảng con trước (khóa ngoại): lặp tới khi xóa hết
            left = []
            for t in tables:
                try:
                    cur.execute(f"DELETE FROM {t} WHERE org_id = %s", (ORG,))
                    conn.commit()
                except Exception:
                    conn.rollback()
                    left.append(t)
            tables = left
            if not tables:
                break
    if tables:
        print("chưa xóa được:", tables)


# ---------------------------------------------------------------- ứng dụng
def current_user(authorization: str = Header(None)):
    uid = (authorization or "").split(" ", 1)[-1]
    if uid not in PEOPLE:
        raise HTTPException(401, "Thiếu mã truy cập")
    name, role, owner, _ = PEOPLE[uid]
    return {"user_id": uid, "user_name": name, "user_role": role, "user_org": Config.ORGNAME, "user_ip": "10.0.0.5", "owner_id": owner}


async def fake_grade(model, runtime, user, prompt, store_key):
    await asyncio.sleep(0.2)
    return ('{"criteria": [{"name": "Đọc và làm sạch dữ liệu", "score": 3.5, "max": 4, "comment": "Xử lý giá trị thiếu đúng"},'
            ' {"name": "Trực quan hóa", "score": 2.5, "max": 3, "comment": "Thiếu nhãn trục ở biểu đồ 2"},'
            ' {"name": "Nhận xét kết quả", "score": 2, "max": 3, "comment": "Cần giải thích tương quan rõ hơn"}],'
            ' "score": 8.0, "feedback": "Bài làm tốt, mã chạy đúng; bổ sung nhãn biểu đồ và phần nhận xét."}',
            {"model": model, "usage": {"total_tokens": 1830}})


async def fake_check(model, runtime, role):
    return None

AR.HOOKS.update(grade=fake_grade, check=fake_check)

app = FastAPI()


@app.get("/api/auth/me")
def me(authorization: str = Header(None)):
    u = current_user(authorization)
    return {**u, "org_id": ORG, "org_name": Config.ORGNAME, "chat_history_enabled": True,
            "chat_history_roles": ["admin", "active", "shared"], "store_info_editable": u["user_role"] == "admin",
            "identity_permissions": []}


@app.get("/api/org/info")
def org_info():
    return {"status": "SUCCESS", "org_id": ORG, "org_name": Config.ORGNAME, "org_url": "https://khoa-cntt.example.edu.vn",
            "location": "LAB-01", "workspace_url": "https://aiwork.example.edu.vn", "gateway_url": "https://aigate.example.edu.vn",
            "network": "internet", "switch_enabled": False,
            "organizations": [{"org_id": ORG, "org_name": Config.ORGNAME, "workspace_url": "https://aiwork.example.edu.vn", "current": True}]}


app.include_router(R.create_edu_info_router(current_user))
app.include_router(R.create_edu_router(current_user))
app.include_router(AR.create_assignment_router(current_user))
app.include_router(XR.create_exam_router(current_user))
app.include_router(GR.create_grad_router(current_user))
app.include_router(DR.create_devops_router(current_user))
app.include_router(XA.create_archive_router(current_user))

# ── Trợ lý AI lập trình: router /api/agent THẬT (agent_gateway; kho khóa trong bộ nhớ, AI Tokens hôm nay giả lập) ──
try:
    from agent_gateway import keys as AgentKeys, quota as AgentQuota  # noqa: E402
    from agent_gateway.router import create_agent_router  # noqa: E402
except ImportError:
    AgentKeys = None
if AgentKeys:
    Config.AGENT_API_ENABLED = True
    Config.BACKEND_URL = "https://aigate.example.edu.vn"
    AgentKeys.store = AgentKeys.MemoryKeyStore()
    AgentQuota.used_lookup = lambda uid, since: {"2001": 412_600, "1001": 1_250_000}.get(uid, 0)
    _now = datetime.now(timezone.utc)
    for _uid, _name, _days, _scopes, _used, _client, _revoke in [
            ("2001", "Qwen Code máy phòng Lab", 7, ["models"], None, "", True),
            ("2001", "Claude Code laptop", 30, ["models", "mcp"], timedelta(hours=3), "claude-cli", False),
            ("2001", "OpenCode bài giảng", 30, ["models", "mcp"], timedelta(minutes=18), "opencode", False)]:
        _, _rec = AgentKeys.issue(current_user(_uid), _name, _days, _scopes)
        if _used:
            AgentKeys.store.rows[_rec["id"]].update(last_used_at=_now - _used, last_client=_client)
        if _revoke:
            AgentKeys.revoke(_rec["id"], current_user(_uid), False)
    app.include_router(create_agent_router(current_user, lambda *a, **k: None))


@app.get("/api/{rest:path}")
def stub(rest: str):
    return []


# ---------------------------------------------------------------- bài tập, thi, tốt nghiệp, DevOps, lưu trữ
def seed_activity():
    now = datetime.now(timezone.utc)
    iso = lambda **kw: (now + timedelta(**kw)).isoformat()
    sv = [str(3000 + i) for i in range(1, 5)]
    with TestClient(app) as api:
        def call(method, url, who, **kw):
            r = api.request(method, url, headers={"Authorization": f"Bearer {who}"}, **kw)
            assert r.status_code == 200, (url, r.status_code, r.text)
            return r.json()

        # Bài tập lớp L1 của GV 2001
        rubric = "Đọc và làm sạch dữ liệu 4; trực quan hóa 3; nhận xét kết quả 3"
        a1 = call("POST", "/api/edu/assignments", "2001", json={
            "class_codes": [L1], "title": "Bài 1 – Khám phá dữ liệu với Pandas", "component": "th", "status": "published",
            "description": "Đọc tệp sales.csv, xử lý giá trị thiếu, vẽ 2 biểu đồ và nhận xét.", "open_at": iso(days=-6),
            "due_at": iso(days=2), "rubric": rubric})["assignments"][0]["id"]
        call("POST", f"/api/edu/assignments/{a1}/attachments", "2001",
             files=[("files", ("sales.csv", b"thang,doanh_thu\n1,120\n2,\n3,150\n", "text/csv"))])
        a2 = call("POST", "/api/edu/assignments", "2001", json={
            "class_codes": [L1], "title": "Bài 2 – Hồi quy tuyến tính", "component": "th", "status": "published",
            "description": "Xây mô hình dự báo doanh thu, đánh giá bằng RMSE.", "open_at": iso(days=-1), "due_at": iso(days=9),
            "rubric": "Mô hình đúng 5; đánh giá 3; trình bày 2"})["assignments"][0]["id"]
        call("POST", "/api/edu/assignments", "2001", json={
            "class_codes": [L1], "title": "Báo cáo giữa kỳ", "component": "gk", "due_at": iso(days=14)})
        nb = b'{"cells": [{"cell_type": "code", "source": ["import pandas as pd\\n", "df = pd.read_csv(\\"sales.csv\\")"]}]}'
        for who in sv[:3]:
            call("POST", f"/api/edu/assignments/{a1}/submit", who, data={"text": "Em nộp bài 1."},
                 files=[("files", ("bai1.ipynb", nb, "application/json"))])
        call("POST", f"/api/edu/assignments/{a2}/submit", sv[0], data={"text": "Bài 2 của em."},
             files=[("files", ("bai2.ipynb", nb, "application/json"))])
        call("POST", f"/api/edu/assignments/{a1}/ai-grade", "2001", json={"model": "qwen3:32b"})
        for _ in range(100):
            rows = call("GET", f"/api/edu/assignments/{a1}/submissions", "2001")["rows"]
            if all((x.get("submission") or {}).get("ai_status") in (None, "done", "error") for x in rows):
                break
            time.sleep(0.1)
        call("PUT", f"/api/edu/assignments/{a1}/grades", "2001",
             json={"grades": [{"owner_id": "SV28001", "score": 8.5, "feedback": "Tốt, nhớ thêm nhãn trục."}]})

        # Thi: Giữa kỳ (trắc nghiệm, đã qua) và Cuối kỳ (tự luận, sắp tới)
        ex = call("POST", "/api/edu/exams", "2001", json={
            "class_codes": [L1], "title": "Cuối kỳ – Khoa học dữ liệu", "kind": "file", "component": "ex",
            "start_at": iso(days=10), "end_at": iso(days=10, minutes=90), "allowed_ips": ["10.0.0.0/24"],
            "proctors": ["GV013"], "require_checkin": True})["exam"]["id"]
        call("POST", f"/api/edu/exams/{ex}/variants", "2001", data={"code": "A"},
             files=[("files", ("de_A.pdf", b"%PDF-1.4 de thi mau", "application/pdf"))])
        call("POST", f"/api/edu/exams/{ex}/variants", "2001", data={"code": "B"},
             files=[("files", ("de_B.pdf", b"%PDF-1.4 de thi mau", "application/pdf"))])
        call("PATCH", f"/api/edu/exams/{ex}", "2001", json={"status": "scheduled"})

        # Tốt nghiệp: cấu hình (Quản trị đào tạo), SV đề xuất đề tài, GVHD nhận
        call("PUT", "/api/edu/graduation/261/settings", "1001", json={
            "grad_course_ids": [GRC], "intern_course_ids": [],
            "specs": [{"code": "KHDL", "name": "Khoa học Dữ liệu"}, {"code": "CNPM", "name": "Công nghệ Phần mềm"}],
            "midterm_slots": [{"id": "001", "start_at": iso(days=12), "end_at": iso(days=12, hours=4), "room": "CS3.G.08.23", "capacity": 6},
                              {"id": "002", "start_at": iso(days=13), "end_at": iso(days=13, hours=4), "room": "CS3.G.08.23", "capacity": 6}]})
        t1 = call("POST", "/api/edu/graduation/261/thesis", sv[0], json={
            "spec": "KHDL", "title": "Trợ lý hỏi đáp quy chế đào tạo dùng RAG", "summary": "Truy xuất văn bản quy chế, trả lời có trích dẫn nguồn.",
            "mentor_id": "GV012"})["thesis"]["id"]
        call("POST", f"/api/edu/theses/{t1}/decision", "2001", json={"accept": True})
        call("POST", f"/api/edu/theses/{t1}/midterm", sv[0], json={"slot": "001"})
        t2 = call("POST", "/api/edu/graduation/261/thesis", sv[1], json={
            "spec": "KHDL", "title": "Dự báo nhu cầu đăng ký học phần", "summary": "Mô hình chuỗi thời gian trên dữ liệu đăng ký các học kỳ.",
            "mentor_id": "GV011"})["thesis"]["id"]
        call("POST", f"/api/edu/theses/{t2}/decision", "2002", json={"accept": True})
        call("POST", "/api/edu/graduation/261/thesis", sv[2], json={
            "spec": "CNPM", "title": "Kiểm thử tự động ứng dụng di động", "summary": "Sinh ca kiểm thử bằng mô hình ngôn ngữ.",
            "mentor_id": "GV013"})

        # DevOps Lab: máy chủ giả lập, gán cho môn, SV xây DevOps
        srv = {"name": "Phòng Lab 1", "host": "192.0.2.11", "port": 22, "capacity": 40,
               "coder_url": "https://coder-{owner}.{server}.lab.example.edu.vn", "jupyter_url": "https://jupyter-{owner}.{server}.lab.example.edu.vn"}
        call("POST", "/api/edu/devops/servers/LAB-01", "1001", json=srv)
        call("POST", "/api/edu/devops/servers/LAB-02", "1001", json=dict(srv, name="Phòng Lab 2 (GPU)", host="192.0.2.12", capacity=12))
        call("POST", "/api/edu/devops/servers/LAB-01/check", "1001")
        call("POST", "/api/edu/devops/servers/LAB-02/check", "1001")
        call("PUT", f"/api/edu/devops/course/261/{DS}/servers", "2001", json={"server_ids": ["LAB-01", "LAB-02"]})
        call("POST", "/api/edu/devops/build", sv[0], json={"server_id": "LAB-01", "term_id": "261", "course_id": DS})
        call("POST", f"/api/edu/devops/course/261/{DS}/build", "2001", json={"server_id": "LAB-01", "owner_ids": ["SV28002", "SV28003"]})

    # Lưu trữ AI-LMS: cây AI-LMS mẫu, đồng bộ một chiều như scripts/edu/migrate_files.py --apply
    site = os.path.join(TMP, "lms", "KhoaCNTT")
    files = {f"Classes/{DS}/Bài giảng/Chuong_1_Tong_quan.pdf": b"%PDF mau",
             f"Classes/{DS}/Sinh viên/3001/Quizz/Bai_1.ipynb": nb, f"Classes/{DS}/Sinh viên/3001/Notes/Ghi_chu.txt": b"ghi chu",
             f"Classes/{DS}/Sinh viên/3002/Quizz/Bai_1.ipynb": nb, f"Classes/{DS}/Projects/3001/DoAn_PhanTichBanHang.zip": b"PK",
             f"Exams/Dethi/{DS}/HK252_CuoiKy_DeA.pdf": b"%PDF mau", f"Exams/Baithi/{DS}/HK252/3001_bai.zip": b"PK"}
    for rel, data in files.items():
        p = os.path.join(site, rel)
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, "wb") as f:
            f.write(data)
    MG.run(site, apply=True)


if __name__ == "__main__":
    import uvicorn
    cleanup()
    atexit.register(cleanup)
    seed_ldap()
    seed_catalog()
    seed_activity()
    print("Sẵn sàng: http://127.0.0.1:8098", flush=True)
    uvicorn.run(app, host="127.0.0.1", port=8098, log_level="warning")
