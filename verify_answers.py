"""정답 파일(담당자가 만든 'N월 구독서비스 통계표' 폴더)과 프로그램 결과를 칸별로 비교하는 검증 도구 (웹과 무관, 정답 파일은 읽기만 함)

사용: python verify_answers.py            → 화면에 요약, 검증결과.xlsx 에 시군구·시트별 상세 저장

비교 방법
  정답 파일은 우리 통계표틀과 양식 버전이 달라 칸 위치가 어긋나므로(3-3 열 수, 3-4 연도, 1-1 시장 목록 배치 등)
  위치가 아니라 '행 이름 + 열 머리글(연·월·항목)'을 열쇠로 같은 의미의 칸끼리 비교한다.
    일반 표    : (행 이름들, (연도, 월, 항목, …))      12월 다음 1월처럼 같은 머리글이 반복되면 순번으로 구분
    시장·상권 표: (시장 이름, (연도, 지표))          연도별 목록이든 한 목록이든 같은 열쇠
    고용 표    : 기간 표기(2025.2/2)는 빼고 성별만 비교 (틀의 기간 머리글이 자료와 달라도 같은 칸)
  정답에 값(숫자 또는 *)이 있는 칸마다 아래 중 하나로 셈
    일치     프로그램 값이 정답과 같음 (숫자는 0.05 이내)
    다름     프로그램 값이 정답과 다름
    빈칸     우리 틀에 그 칸이 있는데 프로그램이 비워 둠 (원자료 없음)
    양식차이 우리 틀에 그 칸 자체가 없음 (정답 양식에만 있는 열·연도)
  구 단위로 나뉘는 시트(전주시 덕진구·완산구)는 정답이 시 하나라 합계에서 빼고 구별로 따로 비교한다.
"""
import collections
import io
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

from report import make_one

BASE = Path(__file__).parent
ANSWER_DIRS = sorted(BASE.glob("*월 구독서비스 통계표*"))   # 예: 9월 구독서비스 통계표(9.30.)/시도/(시도 시군구)구독서비스통계표.xlsx
OUT = BASE / "검증결과.xlsx"
ALL = "사업체·인구·청년·고용"


def is_val(v):
    return (isinstance(v, (int, float)) and not isinstance(v, bool)) or v == "*"


def n(v):
    """머리글·행 이름 정규화: 공백 제거, '2025년'→Y2025, '7월'/7→M7, '2025.2/2(남자)'→P(남자)"""
    s = "" if v is None else re.sub(r"\s+", "", str(v))
    m = re.fullmatch(r"(\d{4})년?", s)
    if m:
        return "Y" + m.group(1)
    if re.fullmatch(r"\d{4}\.\d/2(\(.*\))?", s):
        return "P" + (re.search(r"\(.*\)", s).group(0) if "(" in s else "")
    m = re.fullmatch(r"(\d{1,2})월?", s)
    if m:
        return "M" + m.group(1)
    return s


class _Grid:
    """병합 셀을 고려해 값을 읽는 도우미"""

    def __init__(self, ws):
        self.ws = ws
        self.top = {}
        for mr in ws.merged_cells.ranges:
            for r in range(mr.min_row, mr.max_row + 1):
                for c in range(mr.min_col, mr.max_col + 1):
                    self.top[(r, c)] = (mr.min_row, mr.min_col)

    def v(self, r, c):
        return self.ws.cell(*self.top.get((r, c), (r, c))).value


def grid_cells(ws):
    """일반 표 → {(행 열쇠, 열 열쇠): 값 또는 None}"""
    g = _Grid(ws)
    head = next((r for r in range(1, 12) if n(g.v(r, 1)) == "구분"), None)
    if head is None:
        return None
    def is_data(r):   # A열이 '구분'(병합)이면 머리글 행, 비었으면 B열이 월·연도·기간 표기가 아닐 때만 자료 행
        a, b = n(g.v(r, 1)), n(g.v(r, 2))
        if a == "구분":
            return False
        return bool(a) or (b not in ("", "구분") and not re.fullmatch(r"Y\d{4}|M\d+|P.*", b))
    first = next(r for r in range(head + 1, ws.max_row + 1) if is_data(r))
    ycol = next((c for c in range(2, ws.max_column + 1) if n(g.v(head, c)) not in ("", "구분")), None)
    if ycol is None:
        return None
    # 열 열쇠: 머리글 행들의 글자 (빈 칸은 왼쪽 값을 이어받되, 마지막 머리글 행은 이어받지 않음)
    hrows = list(range(head, first))
    keys, carry, cnt = {}, {}, collections.Counter()
    last_m, y_off, y_seen = None, 0, None   # 12월 다음 1월 → 다음 해 (연도 머리글이 1월 칸에 안 붙은 틀 대비)
    for c in range(ycol, ws.max_column + 1):
        parts = []
        for i, r in enumerate(hrows):
            t = n(g.v(r, c))
            if t:
                carry[r] = t
                for rr in hrows[i + 1:]:
                    carry.pop(rr, None)
            elif r != hrows[-1]:
                t = carry.get(r, "")
            parts.append(t)
        if not any(parts):
            continue
        ys = [p for p in parts if re.fullmatch(r"Y\d{4}", p)]
        ms = [p for p in parts if re.fullmatch(r"M\d+", p)]
        if ys and ms:
            if ys[0] != y_seen:
                y_seen, y_off, last_m = ys[0], 0, None
            m = int(ms[0][1:])
            if last_m is not None and m < last_m:
                y_off += 1
            last_m = m
            parts = [f"Y{int(ys[0][1:]) + y_off}" if p == ys[0] else p for p in parts]
        k = tuple(p for p in parts if p)
        cnt[k] += 1
        keys[c] = k + (cnt[k],)
    out, rc = {}, collections.Counter()
    for r in range(first, ws.max_row + 1):
        lab = tuple(x for x in (n(g.v(r, c)) for c in range(1, ycol)) if x)
        if not lab or str(g.v(r, 1) or "").startswith(("※", "*")):
            continue
        rc[lab] += 1
        for c, k in keys.items():
            v = ws.cell(r, c).value
            out[(lab + (rc[lab],), k)] = v if is_val(v) else None
    return out


def market_cells(ws):
    """전통시장·지역상권 → {((시장 이름,), (연도, 지표)): 값 또는 None}"""
    g = _Grid(ws)
    yr = next((r for r in range(1, 8) if any(re.fullmatch(r"\d{4}년", str(g.v(r, c) or "").strip())
                                               for c in range(1, ws.max_column + 1))), None)
    if yr is None:
        return None
    out = {}
    for c in range(1, ws.max_column + 1):
        y = str(ws.cell(yr, c).value or "").strip()
        if not re.fullmatch(r"\d{4}년", y):
            continue
        gb = max(cc for cc in range(1, c) if str(ws.cell(yr, cc).value or "").strip() == "구분")  # 병합 왼쪽 위 칸
        mcols = [(str(ws.cell(yr + 1, cc).value or "").strip(), cc) for cc in range(c, c + 3)]
        for r in range(yr + 2, ws.max_row + 1):
            name = n(ws.cell(r, gb + 1).value) or n(g.v(r, gb))
            if not name or name.startswith(("※", "*")):
                continue
            for m, cc in mcols:
                v = ws.cell(r, cc).value
                out[((name,), (y, m))] = v if is_val(v) else None
    return out


def cells(ws):
    return (market_cells if ws.title.startswith(("1-1", "1-2")) else grid_cells)(ws) or {}


def same(a, b):
    if a == "*" or b == "*":
        return a == b
    return abs(float(a) - float(b)) < 0.05


def compare(ans_cells, gen_cells):
    c = collections.Counter(정답=len(ans_cells))
    for k, v in ans_cells.items():
        if k not in gen_cells:
            c["양식차이"] += 1
        elif gen_cells[k] is None:
            c["빈칸"] += 1
        elif same(v, gen_cells[k]):
            c["일치"] += 1
        else:
            c["다름"] += 1
    return c


def run():
    detail, split = [], []  # (시군구, 시트, Counter) / 구별 시트 비교
    # 시군구마다 4개 패키지 전체 파일, 없으면 일부 패키지 파일('… - 사업체청년') 중 시트가 가장 많은 것 ('(1)' 사본 제외)
    cand = {}
    for f in (f for d in ANSWER_DIRS for f in d.rglob("*.xlsx") if not f.name.startswith("~$") and "(1)" not in f.name):
        key = re.match(r"\((.+?)\)", f.name)
        cand.setdefault(key.group(1) if key else f.stem, []).append(f)
    files = sorted(min(fs, key=lambda f: (" - " in f.name, -len(openpyxl.load_workbook(f, read_only=True).sheetnames)))
                   for fs in cand.values())
    for f in files:
        m = re.match(r"\((.+?)\)", f.name)
        org = m.group(1) if m else re.sub(r"구독서비스통계표?.*$", "", f.stem)
        print(f"  {org} …", flush=True)
        ans = openpyxl.load_workbook(f, data_only=True)
        buf = io.BytesIO()
        make_one(ALL, org, buf)
        gen = openpyxl.load_workbook(io.BytesIO(buf.getvalue()))
        for name in ans.sheetnames:
            if not re.match(r"\d", name):
                continue
            a = {k: v for k, v in cells(ans[name]).items() if v is not None}
            if not a:
                continue
            if name in gen.sheetnames:
                detail.append((org, name, compare(a, cells(gen[name]))))
                continue
            key = re.match(r"[\d-]+", name).group(0).rstrip("-")
            for s in gen.sheetnames:
                if s.startswith(key + "."):
                    split.append((org, name, s.split(". ", 1)[1], compare(a, cells(gen[s]))))
    return detail, split


COLS = ["정답", "일치", "다름", "빈칸", "양식차이"]


def save(detail, split, by_sheet, total):
    wb = openpyxl.Workbook()
    bold, head = Font(bold=True), PatternFill("solid", fgColor="DCE6F1")

    def table(ws, heads, rows):
        ws.append(heads)
        for c in ws[ws.max_row]:
            c.font, c.fill = bold, head
        for r in rows:
            ws.append(r)

    ws = wb.active
    ws.title = "요약"
    comp = total["일치"] + total["다름"]
    ws.append([f"정답 파일 검증 결과 · 시군구 {len({d[0] for d in detail})}곳 · 비교한 칸 {comp} · 일치 {total['일치']} · "
               f"다름 {total['다름']} · 정확도 {total['일치'] / comp * 100:.2f}%"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([])
    table(ws, ["통계표"] + COLS + ["정확도(%)"],
          [[s] + [c[k] for k in COLS] + [round(c["일치"] / (c["일치"] + c["다름"]) * 100, 2) if c["일치"] + c["다름"] else "-"]
           for s, c in by_sheet.items()])
    ws.column_dimensions["A"].width = 42
    ws2 = wb.create_sheet("시군구·시트별")
    table(ws2, ["시군구", "통계표"] + COLS, [[o, s] + [c[k] for k in COLS] for o, s, c in detail])
    ws2.column_dimensions["A"].width, ws2.column_dimensions["B"].width = 28, 42
    ws3 = wb.create_sheet("구별 시트")
    table(ws3, ["시군구", "정답 시트", "비교한 구"] + COLS, [[o, s, g] + [c[k] for k in COLS] for o, s, g, c in split])
    ws3.column_dimensions["A"].width, ws3.column_dimensions["B"].width = 28, 42
    wb.save(OUT)


if __name__ == "__main__":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
    print("정답 파일과 비교 중")
    detail, split = run()
    by_sheet, total = {}, collections.Counter()
    for _, s, c in detail:
        by_sheet.setdefault(s, collections.Counter()).update(c)
        total.update(c)
    by_sheet = dict(sorted(by_sheet.items()))
    print(f"\n{'통계표':34}" + "".join(f"{k:>8}" for k in COLS))
    for s, c in by_sheet.items():
        print(f"{s:34}" + "".join(f"{c[k]:>8}" for k in COLS))
    comp = total["일치"] + total["다름"]
    print(f"\n비교한 칸 {comp} · 일치 {total['일치']} · 다름 {total['다름']} · 정확도 {total['일치'] / comp * 100:.2f}%")
    if split:
        print("\n구별 시트 (정답은 시 하나, 결과는 구별)")
        for o, s, g, c in split:
            print(f"  {o} {s} vs {g}: 일치 {c['일치']} 다름 {c['다름']}")
    save(detail, split, by_sheet, total)
    print(f"\n상세 결과: {OUT}")
