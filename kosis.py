"""data/ 의 KOSIS 원자료(엑셀)와 인구이동 자료 읽기 — 파일 이름이 아니라 내용으로 종류를 알아봄

KOSIS 엑셀: 시트 '데이터' + '메타정보', 메타정보의 '통계표명'으로 종류 구분
  시군구 경제활동인구 총괄                     → 4-1-1
  시군구/연령별 취업자 및 고용률 (전체|남자|여자) → 4-1-2
  …비경제활동인구…                            → 4-1-3
  시군구/성/연령(5세)별 이동자수               → 3-3 청년이동 (여러 파일·여러 달을 합침)
인구이동 자료: 시트마다 시군구 하나, 1행에 '전입' · '전출' 블록이 나란히 → 2-1-1 · 2-1-2

시군구 이름은 '광주 동구' → '동구', '　　　남  구' → '남구' 처럼 SDC 자료와 같은 꼴로 맞춘다.
"""
import re
from functools import lru_cache
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter

SKIP = {"매핑표.xlsx", "통계표틀.xlsx"}
SIDO_SHORT = ("광주", "전남", "전북", "제주", "전라남도", "전라북도", "광주광역시", "제주특별자치도", "전북특별자치도")
SEXES = ("전체", "남자", "여자")


def _s(v):
    return "" if v is None else " ".join(str(v).replace("　", " ").split())


def region_name(label):
    """'광주 동구' → '동구', '　　　남  구' → '남구', '전주시' → '전주시'"""
    s = _s(label)
    for w in sorted(SIDO_SHORT, key=len, reverse=True):
        if s.startswith(w + " "):
            s = s[len(w) + 1:]
            break
    return s.replace(" ", "") if len(s.replace(" ", "")) <= 4 else s


def _unit_strip(s):
    """'총전입 (명)' → '총전입', '고용률 (%)' → '고용률'"""
    return re.sub(r"\s*\((명|천명|%|％)\)\s*$", "", _s(s))


def data_files(folder):
    return sorted(p for p in Path(folder).rglob("*.xlsx") if not p.name.startswith("~$") and p.name not in SKIP)


@lru_cache(maxsize=256)
def _kind(path, mtime):
    """→ ('kosis', 통계표명) / ('idong', None) / (None, None)"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        names = wb.sheetnames
        if "데이터" in names and "메타정보" in names:
            for row in wb["메타정보"].iter_rows(max_row=10, values_only=True):
                if row and row[0] and "통계표명" in str(row[0]):
                    return "kosis", _s(row[1])
            return "kosis", ""
        first = next(wb.worksheets[0].iter_rows(max_row=1, max_col=1, values_only=True), (None,))
        if _s(first[0]) == "전입":
            return "idong", None
        return None, None
    finally:
        wb.close()


def kind_of(p):
    return _kind(str(p), p.stat().st_mtime)


def _at(path, sheet, i, c):
    """원자료 위치: (파일, 시트, 'D7')  — i·c 는 0부터 센 행·열"""
    return (path, sheet, f"{get_column_letter(c + 1)}{i + 1}")


def _rows(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return [list(r) for r in wb["데이터"].iter_rows(values_only=True)]
    finally:
        wb.close()


# ───────────────────────── 고용 4-1-x ─────────────────────────
@lru_cache(maxsize=64)
def _employment_file(path, mtime, title):
    """→ (시트 열쇠, 성별 또는 None, {시군구: (기간, [(행 이름, [값…], [원자료 위치…])])})"""
    rows = [(i, r) for i, r in enumerate(_rows(path)) if any(v not in (None, "") for v in r)]
    out = {}

    def add(reg, period, label, i, cols, r):
        out.setdefault(region_name(reg), (period, []))[1].append(
            (label, [r[c] for c in cols], [_at(path, "데이터", i, c) for c in cols]))

    if "경제활동인구 총괄" in title:
        head = rows[0][1]                                  # 시점 | 항목 | 시군구…
        period = ""
        for i, r in rows[1:]:
            period = _s(r[0]) or period
            for c in range(2, len(head)):
                if head[c]:
                    add(head[c], period, _unit_strip(r[1]), i, [c], r)
        return "4-1-1", None, out
    if "취업자 및 고용률" in title:
        sex = next((s for s in SEXES if f"({s})" in title), "전체")
        period, regs = _s(rows[0][1][1]), rows[1][1]       # 연령별 | 기간 / (빈칸) | 시군구(2칸씩) / 취업자·고용률
        for i, r in rows[3:]:
            for c in range(1, len(regs), 2):
                if regs[c]:
                    add(regs[c], period, _s(r[0]), i, [c, c + 1], r)
        return "4-1-2", sex, out
    if "비경제활동" in title:
        period, regs = _s(rows[0][1][1]), rows[1][1]       # 항목 | 기간 / (빈칸) | 시군구…
        for i, r in rows[2:]:
            for c in range(1, len(regs)):
                if regs[c]:
                    add(regs[c], period, _unit_strip(r[0]), i, [c], r)
        return "4-1-3", None, out
    return None, None, {}


def employment(folder):
    """→ {'4-1-1': {시군구: (기간 머리글들, [(행 이름, [값…], [원자료 위치…])])}, '4-1-2': …, '4-1-3': …}
    4-1-2 는 전체·남자·여자 파일을 합쳐 한 행에 [전체 취업자, 전체 고용률, 남자 …, 여자 …]"""
    out, by_sex = {}, {}
    for p in data_files(folder):
        kind, title = kind_of(p)
        if kind != "kosis" or "이동자수" in title:
            continue
        key, sex, regs = _employment_file(str(p), p.stat().st_mtime, title)
        if key == "4-1-2":
            for reg, v in regs.items():
                by_sex.setdefault(reg, {})[sex] = v
        elif key:
            for reg, (period, rows) in regs.items():
                out.setdefault(key, {})[reg] = ([period], rows)
    for reg, sexes in by_sex.items():
        if not all(s in sexes for s in SEXES):
            continue
        base = sexes["전체"][1]
        rows = [(lab, [v for s in SEXES for v in sexes[s][1][i][1]], [w for s in SEXES for w in sexes[s][1][i][2]])
                for i, (lab, *_) in enumerate(base)]
        out.setdefault("4-1-2", {})[reg] = ([f"{sexes[s][0]}({s})" for s in SEXES], rows)
    return out


# ───────────────────────── 청년이동 3-3 ─────────────────────────
@lru_cache(maxsize=64)
def _migration_file(path, mtime):
    """KOSIS 다운로드 배치 두 가지 모두 읽음
      가) 1행 기간 · 2행 항목이 열 머리글 (시군구 | 성별 | 연령 | 2025.07 총전입 …)
      나) 항목이 행으로 내려온 꼴         (시군구 | 성별 | 연령 | 항목 | 단위 | 2025.07 월 …)"""
    rows = _rows(path)
    head = next((i for i, r in enumerate(rows[:5]) if len(r) > 4 and _s(r[3]) == "항목"), None)
    if head is not None:
        pcols = [(c, re.sub(r"\s*월$", "", _s(rows[head][c]))) for c in range(5, len(rows[head])) if _s(rows[head][c])]
        recs, reg, sex, age = [], None, None, None
        for i, r in enumerate(rows[head + 1:], head + 1):
            reg = region_name(r[0]) if _s(r[0]) else reg
            sex, age = _s(r[1]) or sex, _s(r[2]) or age
            item = re.sub(r"\[.*?\]", "", _s(r[3])).strip()
            if not item:
                continue
            for c, per in pcols:
                recs.append((reg, sex, age, item, "명", per, r[c] if c < len(r) else None, _at(path, "데이터", i, c)))
        return recs
    periods, items = rows[0], rows[1]
    cur, cols = None, []
    for c in range(3, len(items)):
        cur = _s(periods[c]) or cur
        if items[c]:
            cols.append((c, cur, _unit_strip(items[c])))
    recs, reg, sex = [], None, None
    for i, r in enumerate(rows[2:], 2):
        reg = region_name(r[0]) if _s(r[0]) else reg
        sex = _s(r[1]) or sex
        if not _s(r[2]):
            continue
        for c, per, item in cols:
            recs.append((reg, sex, _s(r[2]), item, "명", per, r[c], _at(path, "데이터", i, c)))
    return recs


def youth_migration(folder):
    """→ fill_template.fill 이 쓰는 꼴의 표 (region, sex, age, item, unit, period, value, src, year, month)"""
    recs = []
    for p in data_files(folder):
        kind, title = kind_of(p)
        if kind == "kosis" and "이동자수" in title:
            recs += _migration_file(str(p), p.stat().st_mtime)
    df = pd.DataFrame(recs, columns=["region", "sex", "age", "item", "unit", "period", "value", "src"])
    if df.empty:
        return None
    df = df.drop_duplicates(["region", "sex", "age", "item", "period"], keep="last")
    m = df["period"].str.extract(r"(\d{4})\.(\d{2})")
    df["year"], df["month"] = m[0].astype(int), m[1].astype(int)
    df["value"] = pd.to_numeric(df["value"], errors="coerce")
    return df


# ───────────────────────── 인구이동 2-1-x ─────────────────────────
def _is_head(lab):
    """묶음 머리 행 ('성별2', '연령대1' …) — 'All'·코드 붙은 항목('1 유소년')·남자·여자가 아닌 행"""
    return lab != "All" and not re.match(r"\d", lab) and lab not in ("남자", "여자")


@lru_cache(maxsize=16)
def _idong_file(path, mtime):
    """→ {시트 이름: {'전입': [(행 이름, [합계, 사유…], [원자료 위치…])], '전출': […]}}

    SAS 결과의 특징: 묶음 머리 행(성별2·연령대1…)에 '첫 항목'(남자·1 유소년…)의 값이 들어가 있고,
    그 첫 항목 행은 비어 있거나 아예 없음. 첫 항목이 무엇인지는 모든 시트를 모아 묶음별 항목 순서로 알아냄."""
    wb = openpyxl.load_workbook(path, data_only=True)
    blocks_by_sheet = {}
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        if not rows or _s(rows[0][0]) != "전입":
            continue
        for s, v in enumerate(rows[0]):
            if _s(v) in ("전입", "전출"):
                e = s + 2
                while e < len(rows[1]) and rows[1][e] is not None:
                    e += 1
                raw = [[_s(r[s]), list(r[s + 1:e]), [_at(path, ws.title, i, c) for c in range(s + 1, e)]]
                       for i, r in enumerate(rows[3:], 3) if _s(r[s])]          # 이름 칸 s, 합계 s+1, 사유 …
                blocks_by_sheet.setdefault(ws.title, {})[_s(v)] = raw
    # 묶음별 항목 순서 (모든 시트 합집합, 코드 순)
    order = {}
    for blocks in blocks_by_sheet.values():
        for raw in blocks.values():
            head = None
            for lab, *_ in raw:
                if _is_head(lab):
                    head = lab
                elif head and lab not in order.setdefault(head, []):
                    order[head].append(lab)
    for labs in order.values():
        labs.sort(key=lambda l: (0, l) if l in ("남자", "여자") else (1, int(re.match(r"\d+", l).group(0))))
    out = {}
    for title, blocks in blocks_by_sheet.items():
        for name, raw in blocks.items():
            rows_out, head = [], None
            for i, (lab, vals, at) in enumerate(raw):
                if _is_head(lab):
                    head = lab
                    group = []
                    for lab2, vals2, _ in raw[i + 1:]:
                        if _is_head(lab2):
                            break
                        group.append((lab2, vals2))
                    has = {l for l, v in group if any(x is not None for x in v)}
                    first = next((l for l in order.get(head, []) if l not in has), None)
                    if first and any(v is not None for v in vals):
                        rows_out.append((first, vals, at))    # 머리 행 값 = 빠진 첫 항목
                    continue
                if lab == "All":
                    lab = "합계"
                if any(v is not None for v in vals):
                    rows_out.append((lab, vals, at))
            out.setdefault(title, {})[name] = [(re.sub(r"^\d+\s+", "", l), v, a) for l, v, a in rows_out]
    return out


def idong(folder):
    """→ {시트 이름(시군구): {'전입': […], '전출': […]}} (여러 파일이면 합침)"""
    out = {}
    for p in data_files(folder):
        if kind_of(p)[0] == "idong":
            out.update(_idong_file(str(p), p.stat().st_mtime))
    return out


def sdc_inputs(folder):
    """data/ 바로 아래의 SDC 자료 (KOSIS·인구이동·틀·매핑표 제외)"""
    return [p for p in data_files(folder) if p.parent == Path(folder) and kind_of(p)[0] is None]
