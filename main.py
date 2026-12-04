import io, os, re, secrets, shutil, sqlite3, zipfile
from urllib.parse import quote
from datetime import datetime
from pathlib import Path
from typing import List
from fastapi import FastAPI, Request, Form, Depends, HTTPException
from fastapi.responses import RedirectResponse, FileResponse, Response
from fastapi.security import HTTPBasic, HTTPBasicCredentials
from openpyxl import load_workbook
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from report import make_report, packages, read_report

BASE = Path(__file__).parent
# Vercel 같은 서버리스 환경은 코드 폴더에 쓸 수 없어서, 쓰는 파일(DB·생성 파일)은 /tmp 아래에 둠
WORK = Path("/tmp/statmatch") if os.getenv("VERCEL") else BASE
WORK.mkdir(parents=True, exist_ok=True)
STORAGE = WORK / "storage"; STORAGE.mkdir(exist_ok=True)   # 웹에 공개되지 않는 폴더
RESULT = WORK / "결과"                                       # 만든 통계표를 담당자가 바로 열어 볼 수 있게 한 벌 더 저장
DB = WORK / "demo.db"
ADMIN_PW = os.getenv("ADMIN_PASSWORD")   # 포트폴리오 시연용: 설정하지 않으면 담당자 화면을 비밀번호 없이 공개

app = FastAPI(title="지자체 데이터 구독 - 시연")
tpl = Jinja2Templates(directory=str(BASE / "templates"))
app.mount("/static", StaticFiles(directory=str(BASE / "static")), name="static")   # 화면용 정적 파일
sec = HTTPBasic(auto_error=False)

def db():
    c = sqlite3.connect(DB); c.row_factory = sqlite3.Row; return c

with db() as c:
    c.executescript("""
    CREATE TABLE IF NOT EXISTS requests(id INTEGER PRIMARY KEY, code TEXT UNIQUE, org TEXT, package TEXT,
        purpose TEXT, email TEXT, status TEXT DEFAULT '접수', created TEXT, decided TEXT, file_path TEXT);
    CREATE TABLE IF NOT EXISTS logs(id INTEGER PRIMARY KEY, request_id INTEGER, at TEXT, event TEXT, ip TEXT);
    """)

def now(): return datetime.now().isoformat(timespec="seconds")
def log(c, rid, ev, req): c.execute("INSERT INTO logs(request_id,at,event,ip) VALUES(?,?,?,?)",
                                    (rid, now(), ev, req.client.host if req.client else "-"))

def admin(cred: HTTPBasicCredentials | None = Depends(sec)):
    if not ADMIN_PW:
        return
    if not cred or not secrets.compare_digest(cred.password.encode(), ADMIN_PW.encode()):
        raise HTTPException(401, headers={"WWW-Authenticate": "Basic"})

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

def to_result(code, org, package, path):
    """승인·재생성한 통계표를 결과 폴더에도 복사 (내부망용 통계표만들기.bat 과 같은 이름 규칙)"""
    RESULT.mkdir(exist_ok=True)
    safe = lambda t: re.sub(r'[\\/:*?"<>|\s,]+', "_", t).strip("_")
    shutil.copy2(path, RESULT / f"{code}_{safe(org)}_{package}_통계표{Path(path).suffix}")


INTERNAL_SHEETS = ("시연안내", "매칭내역", "자료출처")   # 담당자 점검용 시트 — 신청자에게는 빼고 보냄


def _strip_xlsx(data):
    """엑셀(바이트)에서 담당자 점검용 시트를 지운 사본(바이트)"""
    wb = load_workbook(io.BytesIO(data))
    for name in INTERNAL_SHEETS:
        if name in wb.sheetnames:
            del wb[name]
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def send_file(r, for_applicant=False):
    """승인 파일 내려주기: 시군구 1곳이면 .xlsx, 여러 곳이면 시군구별 엑셀을 묶은 .zip
    for_applicant=True(신청자 다운로드)면 시연안내·매칭내역·자료출처 시트를 뺀 사본을 보냄 (저장된 원본은 그대로)"""
    zipped = r["file_path"].endswith(".zip")
    name = f"{r['org'].replace(',', '_').replace(' ', '')}_{r['package']}_통계표" + (".zip" if zipped else ".xlsx")
    media = "application/zip" if zipped else XLSX
    if not for_applicant:
        return FileResponse(r["file_path"], filename=name, media_type=media)
    raw = Path(r["file_path"]).read_bytes()
    if zipped:
        buf = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(raw)) as src, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as dst:
            for n in src.namelist():
                d = src.read(n)
                dst.writestr(n, _strip_xlsx(d) if n.endswith(".xlsx") else d)
        raw = buf.getvalue()
    else:
        raw = _strip_xlsx(raw)
    return Response(raw, media_type=media,
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"})

# ---------- 신청자 ----------
DESC = {"사업체": "전통시장·지역상권, 월별 사업체 현황(성·연령/개·폐업/산업분류)",
        "인구": "인구이동(이동사유별 전입·전출), 1인가구(거처종류·소득)",
        "청년": "청년 취업·창업·이동·주거 현황",
        "고용": "시군구 고용현황(경제활동인구, 성·연령별 취업자·고용률)"}

def pkg_info():
    """패키지 목록은 통계표틀.xlsx 에서 읽음 (새 패키지가 틀에 추가되면 자동으로 화면에 나옴)
    설명이 따로 없는 새 패키지는 시트 이름으로 설명을 만듦"""
    sheets = packages()
    return {k: DESC.get(k) or ", ".join(re.sub(r"^[\d-]+\.\s*", "", n) for n in v) for k, v in sheets.items()}, sheets

@app.get("/")
def guide(request: Request):
    info, sheets = pkg_info()
    return tpl.TemplateResponse(request, "guide.html", {"info": info, "sheets": sheets})

@app.get("/apply")
def apply_form(request: Request):
    info, sheets = pkg_info()
    return tpl.TemplateResponse(request, "apply.html", {"info": info, "sheets": sheets})

@app.post("/apply")
def apply(org: str = Form(...), package: List[str] = Form(...), purpose: str = Form(...), email: str = Form(...)):
    names = list(packages())
    if not package or any(p not in names for p in package): raise HTTPException(400)
    package = "·".join(p for p in names if p in package)   # 여러 개 선택 가능 → '사업체·청년' 처럼 저장
    code = secrets.token_hex(4).upper()          # 순번이 아니라 추측 불가한 신청번호
    with db() as c:
        c.execute("INSERT INTO requests(code,org,package,purpose,email,created) VALUES(?,?,?,?,?,?)",
                  (code, org.strip(), package, purpose.strip(), email.strip().lower(), now()))
    return RedirectResponse(f"/done/{code}", 303)

@app.get("/done/{code}")
def done(request: Request, code: str):
    return tpl.TemplateResponse(request, "done.html", {"code": code})

@app.get("/status")
def status_form(request: Request):
    return tpl.TemplateResponse(request, "status.html", {"r": None, "msg": None, "email": None})

@app.post("/status")
def status(request: Request, code: str = Form(...), email: str = Form(...)):
    email_n = email.strip().lower()
    with db() as c:
        r = c.execute("SELECT * FROM requests WHERE code=? AND email=?", (code.strip().upper(), email_n)).fetchone()
    return tpl.TemplateResponse(request, "status.html",
        {"r": r, "msg": None if r else "일치하는 신청이 없습니다.", "email": email_n})

# 신청자 본인확인(신청번호+이메일)만으로 그 자리에서 바로 다운로드 (이메일 발송 없이도 사용 가능)
@app.post("/status/download")
def status_download(request: Request, code: str = Form(...), email: str = Form(...)):
    code_n, email_n = code.strip().upper(), email.strip().lower()
    with db() as c:
        r = c.execute("SELECT * FROM requests WHERE code=? AND email=?", (code_n, email_n)).fetchone()
        if not r or r["status"] != "승인" or not r["file_path"]:
            return tpl.TemplateResponse(request, "status.html",
                {"r": r, "msg": "다운로드할 수 없는 상태입니다.", "email": email_n})
        log(c, r["id"], "다운로드", request)
    return send_file(r, for_applicant=True)

# ---------- 담당자 ----------
@app.get("/admin", dependencies=[Depends(admin)])
def admin_list(request: Request):
    with db() as c:
        rows = c.execute("SELECT * FROM requests ORDER BY id DESC").fetchall()
        logs = c.execute("SELECT l.*, r.code FROM logs l JOIN requests r ON r.id=l.request_id ORDER BY l.id DESC LIMIT 15").fetchall()
    cnt = {k: sum(1 for r in rows if r["status"] == k) for k in ("접수", "승인", "반려")}
    return tpl.TemplateResponse(request, "admin.html", {"rows": rows, "logs": logs, "cnt": cnt})

@app.post("/admin/{rid}/approve", dependencies=[Depends(admin)])
def approve(request: Request, rid: int):
    with db() as c:
        r = c.execute("SELECT * FROM requests WHERE id=?", (rid,)).fetchone()
        if not r or r["status"] != "접수": raise HTTPException(400, "처리할 수 없는 신청입니다.")
        path = STORAGE / f"{r['code']}_{r['package']}.xlsx"
        how, path = make_report(r["package"], r["org"], str(path))    # ← 엑셀 자동 생성 (시군구 여러 곳이면 zip)
        to_result(r["code"], r["org"], r["package"], path)
        c.execute("UPDATE requests SET status='승인', decided=?, file_path=? WHERE id=?", (now(), str(path), rid))
        log(c, rid, f"승인·파일생성 ({how})", request)
    return tpl.TemplateResponse(request, "approved.html", {"r": r, "how": how, "parts": read_report(path), "fresh": True})


@app.get("/admin/{rid}/check", dependencies=[Depends(admin)])
def check(request: Request, rid: int):
    """승인된 건의 점검 화면: 시트별 입력 칸 수 · 원자료 대조 · 확인 필요 항목 (만든 파일에서 읽음)"""
    with db() as c:
        r = c.execute("SELECT * FROM requests WHERE id=?", (rid,)).fetchone()
        if not r or r["status"] != "승인" or not r["file_path"]:
            raise HTTPException(400, "점검할 수 없는 신청입니다.")
        how = c.execute("SELECT event FROM logs WHERE request_id=? AND (event LIKE '승인%' OR event LIKE '통계표 재생성%') "
                        "ORDER BY id DESC LIMIT 1", (rid,)).fetchone()
    return tpl.TemplateResponse(request, "approved.html",
                                {"r": r, "how": how["event"] if how else "", "parts": read_report(r["file_path"]), "fresh": False})

@app.post("/admin/{rid}/reject", dependencies=[Depends(admin)])
def reject(request: Request, rid: int):
    with db() as c:
        c.execute("UPDATE requests SET status='반려', decided=? WHERE id=? AND status='접수'", (now(), rid))
        log(c, rid, "반려", request)
    return RedirectResponse("/admin", 303)

@app.post("/admin/{rid}/regenerate", dependencies=[Depends(admin)])
def regenerate(request: Request, rid: int):
    """이미 승인된 건의 통계표를 현재 data/ 틀·KOSIS 파일 기준으로 다시 생성 (재승인 없이 덮어쓰기)."""
    with db() as c:
        r = c.execute("SELECT * FROM requests WHERE id=?", (rid,)).fetchone()
        if not r or r["status"] != "승인":
            raise HTTPException(400, "재생성할 수 없는 신청입니다.")
        path = r["file_path"] or str(STORAGE / f"{r['code']}_{r['package']}.xlsx")
        how, path = make_report(r["package"], r["org"], path)
        to_result(r["code"], r["org"], r["package"], path)
        c.execute("UPDATE requests SET file_path=? WHERE id=?", (path, rid))
        log(c, rid, f"통계표 재생성 ({how})", request)
    return RedirectResponse(f"/admin/{rid}/check", 303)

@app.get("/admin/{rid}/download", dependencies=[Depends(admin)])
def admin_download(request: Request, rid: int):
    with db() as c:
        r = c.execute("SELECT * FROM requests WHERE id=?", (rid,)).fetchone()
        if not r or r["status"] != "승인" or not r["file_path"]:
            raise HTTPException(400, "다운로드할 수 없는 신청입니다.")
        log(c, rid, "관리자 다운로드", request)
    return send_file(r)
