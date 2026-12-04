"""승인 시 패키지별 엑셀 산출물 생성.
- 통계표 틀(data/통계표틀.xlsx)에서 패키지(1~4)에 해당하는 시트만 남기고 지자체명을 치환
- SDC 자료(data/ 바로 아래 *.xlsx): sdc.py 로 읽고, 틀 시트마다 맞는 SDC 표를 자동으로 골라 입력 (sdc_fill.match_sheet)
    시장·상권 표(이름이 시군구마다 다름) → sanggwon.py / 나머지 → sdc_fill.py
- KOSIS 원자료(고용 4-1-x, 청년이동 3-3)와 인구이동(2-1-x): kosis.py 가 data/ 하위 폴더까지 내용으로 찾아 읽음
- 자료가 없거나 기관명이 자료의 시군구와 맞지 않는 시트: 빈칸으로 두고 '시연안내' 시트에 기록 (가짜 숫자 넣지 않음)"""
import io
import os
import re
import tempfile
import threading
import zipfile
from pathlib import Path
from copy import copy
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Font
from openpyxl.utils import get_column_letter
import mapping
from fill_template import build_maps, fill, merged_value, norm as k_norm, norm_age
from sanggwon import fill_sanggwon, read_raw as read_sanggwon, sido_of
import kosis
from sdc import read_sdc
from sdc_fill import match_sheet, kind_of, fill_grid, add_other_sex_row, set_title, sheet_key

DATA = Path(__file__).parent / "data"
_PKG_CACHE = {}


def packages():
    """통계표틀.xlsx 에서 패키지 목록을 읽음 → {패키지 이름: [시트 이름...]} (번호 순)
    - 시트 이름 앞 번호(1-, 2-, …)가 패키지 번호, '목차' 시트의 'OO패키지' 머리글 순서가 이름
    - 틀에 '5-1. …' 시트를 넣고 목차에 '△△패키지' 를 적으면 코드 수정 없이 새 패키지로 인식
      (목차에 이름이 없으면 '5번' 처럼 번호로 표시). 틀 파일이 바뀌면 다음 호출 때 다시 읽음"""
    tmpl = DATA / "통계표틀.xlsx"
    if not tmpl.exists():
        return {}
    stamp = tmpl.stat().st_mtime
    if _PKG_CACHE.get("stamp") != stamp:
        wb = load_workbook(tmpl, read_only=True)
        names = []
        if "목차" in wb.sheetnames:
            for row in wb["목차"].iter_rows(values_only=True):
                heads = [str(v).strip() for v in row if v is not None and str(v).strip().endswith("패키지")]
                if heads:
                    names = [re.sub(r"\s*패키지$", "", h) for h in heads]
                    break
        by_no = {}
        for s in wb.sheetnames:
            m = re.match(r"\s*(\d+)-", s)
            if m:
                by_no.setdefault(int(m.group(1)), []).append(s)
        wb.close()
        pkgs, prefix = {}, {}
        for no in sorted(by_no):
            name = names[no - 1] if no <= len(names) and names[no - 1] else f"{no}번"
            pkgs[name], prefix[name] = by_no[no], f"{no}-"
        _PKG_CACHE.update(stamp=stamp, pkgs=pkgs, prefix=prefix)
    return _PKG_CACHE["pkgs"]


def prefix_of(name):
    """패키지 이름 → 시트 번호 머리 ('청년' → '3-')"""
    packages()
    return _PKG_CACHE["prefix"][name]
# 기관명 앞에 붙을 수 있는 시도 표기 → 시도 (긴 것부터 떼어냄)
SIDO_WORDS = {"전남광주통합특별시": "전남광주통합특별시", "전북특별자치도": "전북특별자치도", "제주특별자치도": "제주특별자치도",
              "광주광역시": "전남광주통합특별시", "전라남도": "전남광주통합특별시", "전라북도": "전북특별자치도",
              "전남": "전남광주통합특별시", "전북": "전북특별자치도", "광주": "전남광주통합특별시", "제주": "제주특별자치도"}
# 기관명이 시도 이름'뿐'일 때 가져올 범위 (통합특별시 안에서도 옛 광주광역시·전라남도 구역은 나눠서)
GWANGJU_GU = {"동구", "서구", "남구", "북구", "광산구"}
AREA = {
    "전남광주통합특별시": lambda r: sido_of(r) == "전남광주통합특별시",
    "광주광역시": lambda r: r in GWANGJU_GU, "광주": lambda r: r in GWANGJU_GU,
    "전라남도": lambda r: sido_of(r) == "전남광주통합특별시" and r not in GWANGJU_GU,
    "전남": lambda r: sido_of(r) == "전남광주통합특별시" and r not in GWANGJU_GU,
    "전북특별자치도": lambda r: sido_of(r) == "전북특별자치도", "전라북도": lambda r: sido_of(r) == "전북특별자치도",
    "전북": lambda r: sido_of(r) == "전북특별자치도",
    "제주특별자치도": lambda r: sido_of(r) == "제주특별자치도", "제주": lambda r: sido_of(r) == "제주특별자치도",
}

def pick_regions(org, regions):
    """신청 기관명에 맞는 SDC·KOSIS 시군구 목록 (못 찾으면 빈 목록 → 그 시트는 빈칸)
      1) 매핑표 '기관명' 시트에 등록된 별칭
      2) 같은 이름 → 포함(전주시 → 전주시 덕진구·완산구)
      3) 앞의 시도 표기를 떼고 다시 2)  ('전라남도 나주시' → 나주시, '광주 동구' → 동구)
      4) 기관명이 시도 이름뿐이면 그 범위의 시군구 전부 ('전북' → 전북 시군구, '광주' → 광주 5개 구, '전남' → 전남 시군)
         시도 뒤에 시군구가 붙었는데 그 시군구가 자료에 없으면 → 빈 목록 (시도 전체로 넓히지 않음)
    """
    parts = [p for p in re.split(r"[,，/、·]+|\s및\s", org) if p.strip()]
    if len(parts) > 1:  # '전주, 군산' → 전주 + 군산 각각 찾아 합침
        return list(dict.fromkeys(r for p in parts for r in pick_regions(p, regions)))
    nos = lambda s: re.sub(r"\s+", "", s)
    o = nos(org)
    alias = mapping.load()["org_alias"]
    if o in alias:
        return [r for r in regions if r in alias[o]]

    def find(name):
        exact = [r for r in regions if nos(r) == name]
        return exact or [r for r in regions if len(name) >= 2 and name in nos(r)]

    rest, word, names = o, None, [o]
    while True:  # '전라남도 나주시' → ('나주시', '전라남도') / '전북' → ('', '전북')
        w = next((w for w in SIDO_WORDS if rest.startswith(w)), None)
        if not w:
            break
        rest, word = rest[len(w):], w
        names.append(rest)  # '제주특별자치도제주시' → '제주시' → '시': 떼어 낼 때마다 차례로 찾아봄
    for name in dict.fromkeys(names):
        hit = find(name) if name else []
        if hit:
            return hit
    if word and not rest:
        return [r for r in regions if AREA[word](r)]
    return []

def org_title(org):
    """제목에 쓸 기관명: 앞의 시도 표기를 정식 이름으로 ('전북 군산시' → '전북특별자치도 군산시')"""
    o = " ".join(org.split())
    w = next((w for w in SIDO_WORDS if o.replace(" ", "").startswith(w)), None)
    if not w:
        return o
    rest = o.replace(" ", "")[len(w):]
    return f"{SIDO_WORDS[w]} {rest}" if rest else SIDO_WORDS[w]

def split_sheet(wb, ws, regions, prefix):
    """틀 시트를 시군구 수만큼 복사해 원래 자리에 차례로 끼우고 원본은 삭제 → [(시트, 시군구)]"""
    pos, targets = wb.index(ws), []
    for i, region in enumerate(regions):
        cp = wb.copy_worksheet(ws)
        cp.title = f"{prefix}. {region}"[:31]
        cp.freeze_panes = ws.freeze_panes
        wb.move_sheet(cp, pos + i - wb.index(cp))
        targets.append((cp, region))
    wb.remove(ws)
    return targets

def toc_title(org, regions):
    """목차 제목의 기관명: '전주시' → '전북특별자치도 전주시' (매칭된 시군구가 모두 같은 시도일 때 시도를 붙임)"""
    t = org_title(org)
    sidos = {sido_of(r) for r in regions}
    if len(sidos) == 1:
        sido = sidos.pop()
        if not t.replace(" ", "").startswith(sido):
            t = f"{sido} {t}"
    return t


def build_toc(wb, names, title):
    """'목차' 시트를 신청한 패키지만 남겨 다시 배치 (담당자가 보내는 9월 통계표와 같은 모양)
    - 틀의 패키지 박스(머리글 'OO패키지' + 아래 링크들) 중 신청한 것만, 틀 순서대로 B열부터 한 칸씩 띄워 붙임
    - 제목: 「지역 맞춤형 데이터 구독서비스」 통계표(시도 시군구), 제목 칸 폭도 박스에 맞춤
    - 링크가 가리키는 시트가 시군구별로 나뉘었으면('1-1. 덕진구' 등) 그 첫 시트로 연결"""
    if "목차" not in wb.sheetnames:
        return
    ws = wb["목차"]
    boxes = []                                   # (패키지 이름, 머리글 행, 시작 열, 끝 열)
    for rng in list(ws.merged_cells.ranges):
        v = ws.cell(rng.min_row, rng.min_col).value
        if isinstance(v, str) and v.strip().endswith("패키지"):
            boxes.append((re.sub(r"\s*패키지$", "", v.strip()), rng.min_row, rng.min_col, rng.max_col))
    if not boxes:
        return
    boxes.sort(key=lambda b: b[2])
    head, last_row, start = boxes[0][1], ws.max_row, boxes[0][2]

    # 1) 박스 내용(값·서식·링크·열 너비)을 떠 두고 자리를 비움
    saved = {}
    for name, _, c0, c1 in boxes:
        cells = [(r - head, c - c0, ws.cell(r, c).value, copy(ws.cell(r, c)._style), copy(ws.cell(r, c).hyperlink))
                 for r in range(head, last_row + 1) for c in range(c0, c1 + 1)]
        widths = [ws.column_dimensions[get_column_letter(c)].width
                  if get_column_letter(c) in ws.column_dimensions else None for c in range(c0, c1 + 1)]
        saved[name] = (cells, widths)
        ws.unmerge_cells(start_row=head, start_column=c0, end_row=head, end_column=c1)
    blank = copy(ws.cell(last_row + 1, ws.max_column + 1)._style)
    for r in range(head, last_row + 1):
        for c in range(start, boxes[-1][3] + 1):
            cell = ws.cell(r, c)
            cell.value, cell.hyperlink, cell._style = None, None, copy(blank)
    for c in range(start, boxes[-1][3] + 1):
        ws.column_dimensions.pop(get_column_letter(c), None)

    # 2) 신청한 패키지만 왼쪽부터 다시 놓기
    def relink(loc):
        m = re.match(r"'?(.+?)'?!(\w+)$", loc or "")
        if not m or m.group(1) in wb.sheetnames:
            return loc
        key = sheet_key(m.group(1))
        alt = next((s for s in wb.sheetnames if key and sheet_key(s) == key), None)
        return f"'{alt}'!{m.group(2)}" if alt else loc

    col, end = start, start
    for name, _, c0, c1 in boxes:
        if name not in names:
            continue
        cells, widths = saved[name]
        for dr, dc, v, style, link in cells:
            cell = ws.cell(head + dr, col + dc)
            cell._style = style
            # 링크 하나가 B7:D7 처럼 여러 칸에 걸려 있으면 openpyxl 이 빈 칸(C7·D7)에 링크 주소를 글자로 채워 읽음
            # → 그런 칸은 원래대로 비워 둠 (글자 있는 칸에만 링크)
            if link is not None and link.location and v != link.location:
                link.ref, link.location = cell.coordinate, relink(link.location)
                cell.hyperlink = link
                cell.value = v
            else:
                cell.hyperlink, cell.value = None, None if link is not None else v
        for dc, w in enumerate(widths):
            if w:
                ws.column_dimensions[get_column_letter(col + dc)].width = w
        ws.merge_cells(start_row=head, start_column=col, end_row=head, end_column=col + c1 - c0)
        end = col + c1 - c0
        col = end + 2

    # 3) 제목: 기관명 넣고, 칸 폭을 남은 박스에 맞춤 (박스가 적어도 제목 글자가 들어가게 최소 9칸)
    rng = next((r for r in ws.merged_cells.ranges if r.min_row < head and r.min_col == start), None)
    if rng is None:
        return
    top = ws.cell(rng.min_row, rng.min_col)
    side, style, font = top.border.left, copy(top._style), copy(top.font)
    r0, r1, old_end = rng.min_row, rng.max_row, rng.max_col
    ws.unmerge_cells(str(rng))
    for r in range(r0, r1 + 1):
        for c in range(start, old_end + 1):
            ws.cell(r, c)._style = copy(blank)
    base = re.sub(r"\(.*\)\s*$", "", str(top.value or "「지역 맞춤형 데이터 구독서비스」 통계표")).rstrip()
    text = f"{base}({title})"
    # 제목 글자가 다 들어갈 만큼 칸을 넓힘 (한글 1자 ≈ 열 너비 1.6, 글자 크기·굵기 반영)
    need = sum(1.6 if ord(ch) > 127 else 1 for ch in text) * (font.sz or 11) / 11 * (1.1 if font.b else 1) + 4
    default = ws.sheet_format.defaultColWidth or 9
    width = lambda c: ws.column_dimensions[get_column_letter(c)].width \
        if get_column_letter(c) in ws.column_dimensions and ws.column_dimensions[get_column_letter(c)].width else default
    new_end, total = start, width(start)
    while new_end < end or total < need:
        new_end += 1
        total += width(new_end)
    top._style = style
    top.value = text
    for r in range(r0, r1 + 1):
        for c in range(start, new_end + 1):
            cell = ws.cell(r, c)
            if (r, c) != (r0, start):
                cell._style = copy(blank)
            cell.border = Border(left=side if c == start else None, right=side if c == new_end else None,
                                 top=side if r == r0 else None, bottom=side if r == r1 else None)
    ws.merge_cells(start_row=r0, start_column=start, end_row=r1, end_column=new_end)


def fill_rows(ws, src, trace, diag):
    """고용 4-1-x: 틀의 '구분' 아래 행에 차례로 값을 넣고, 기간 머리글도 자료 것으로 → 넣은 칸 수
    (틀 행 이름이 자료와 조금 달라도('30~39세' ↔ '30 - 49세') 순서가 같으므로 순서대로 넣음)"""
    heads, rows = src
    h = next(r for r in range(1, 10) if str(ws.cell(r, 1).value or "").strip() == "구분")
    hcols = [c for c in range(2, ws.max_column + 1) if ws.cell(h, c).value not in (None, "")]
    match = []
    for c, text in zip(hcols, heads):
        match.append(("열", str(ws.cell(h, c).value).strip(), text, "자료의 기간 머리글로 바꿈"))
        ws.cell(h, c).value = text
    targets = [r for r in range(h + 1, ws.max_row + 1)
               if str(ws.cell(r, 1).value or "").strip() and not str(ws.cell(r, 1).value).startswith(("※", "*"))]
    if len(targets) != len(rows):
        diag["rows"] = [f"틀 {len(targets)}행 ↔ 자료 {len(rows)}행 (순서대로 넣어서 개수가 다르면 확인 필요)"]
    n = 0
    for i, (r, (lab, vals, srcs)) in enumerate(zip(targets, rows), 1):
        match.append(("행", str(ws.cell(r, 1).value).strip(), lab, f"순서대로 ({i}번째 줄)"))
        for j, (v, at) in enumerate(zip(vals, srcs)):
            if v not in (None, ""):
                ws.cell(r, 2 + j).value = v
                trace.append((ws.title, ws.cell(r, 2 + j).coordinate, v, at))
                n += 1
    diag["match"] = match
    diag["source"] = sorted({(a[0], a[1]) for _, _, ss in rows for a in ss if a})
    return n


def fill_idong(ws, rows, trace, diag):
    """인구이동 2-1-x: B열 행 이름(합계·남자·유소년·20~24세 …)이 같은 행에 [합계, 사유별…] → 넣은 칸 수
    원자료가 비식별 처리 전 값이라, 표 각주 규칙대로 5 미만 값은 '*' 로 바꿔 넣음
    ('연관 항목' 추가 비식별은 담당자 확인 필요 → 시연안내에 표시)"""
    alias = mapping.load()["row_alias"]          # 매핑표 '행 이름': 틀 글자 → 자료 글자
    nos = lambda x: re.sub(r"\s+", "", str(x))
    where, labels = {}, {}
    for r in range(6, ws.max_row + 1):          # 행 이름: B열, 비었으면 병합된 A열('합계' 처럼 A:B 병합)
        lab = ws.cell(r, 2).value or merged_value(ws, r, 1)
        if lab and not str(lab).startswith(("※", "*")):
            where.setdefault(nos(alias.get(str(lab).strip(), lab)), r)   # 매핑표로 바꾼 글자
            where.setdefault(nos(lab), r)                                # 원래 글자 (예: '합계 → All' 은 SDC 용)
            labels[r] = str(lab).strip()
    n, used, got = 0, set(), {}
    for lab, vals, srcs in rows:
        r = where.get(nos(lab))
        if r is None:
            continue
        used.add(r)
        got.setdefault(r, lab)
        for j, (v, at) in enumerate(zip(vals, srcs)):
            if v not in (None, ""):
                small = isinstance(v, (int, float)) and not isinstance(v, bool) and v < 5
                ws.cell(r, 3 + j).value = "*" if small else v
                trace.append((ws.title, ws.cell(r, 3 + j).coordinate, ws.cell(r, 3 + j).value, at))
                n += 1
    diag["rows"] = [labels[r] for r in labels if r not in used]
    diag["data_rows"] = [lab for lab, *_ in rows if where.get(nos(lab)) not in used]
    diag["match"] = [("행", labels[r], got.get(r),
                      "연결 안 됨 → 빈칸" if r not in got else
                      ("같은 글자" if nos(labels[r]) == nos(got[r]) else "매핑표 '행 이름'")) for r in labels]
    diag["match"].append(("열", "합계 · 이동사유(직업~기타)", "합계 · 사유 코드 1~6, 9", "순서대로 (코드 순)"))
    diag["source"] = sorted({(a[0], a[1]) for _, _, ss in rows for a in ss if a})
    return n


def fill_mig_sheet(t, mig, region, trace, diag):
    """청년이동 3-3: 틀 머리글(연·월·항목)과 행(성별·연령)으로 KOSIS 값을 찾아 넣음 (매핑표 '행 이름' 적용)"""
    alias = mapping.load()["row_alias"]
    rm, cm = build_maps(t, 3, 4, 5, 3, 1, 2, 6)
    shown = {}                                      # 바꾼 글자 → 틀 원래 글자 (안내용)
    rm2 = {}
    for (sex, age), r in rm.items():
        a = alias.get(age, age); shown[a] = age; rm2[(sex, a)] = r
    cm2 = {}
    for (y, m, item), c in cm.items():
        it = alias.get(item, item); shown[it] = item; cm2[(y, m, it)] = c
    n, report = fill(t, mig, region, rm2, cm2, trace)
    bad_rows = {shown.get(age, age) for _, _, age, _, _, st in report if st == "KOSIS에 없는 연령구간"}
    bad_cols = {shown.get(item, item) for _, _, _, _, item, st in report if st.startswith(("KOSIS에 없는 항목", "항목 모호"))}
    d = mig[mig.region == region]
    t_ages = {norm_age(a) for _, a in rm2}
    t_items = {k_norm(i) for _, _, i in cm2}
    diag["rows"], diag["cols"] = sorted(bad_rows), sorted(bad_cols)
    diag["data_rows"] = sorted(a for a in d.age.unique() if norm_age(a) not in t_ages)
    diag["data_cols"] = sorted(i for i in d["item"].unique() if k_norm(i) not in t_items)
    ages = {norm_age(a): a for a in d.age.unique()}
    items = {k_norm(i): i for i in d["item"].unique()}
    match = []
    for sex, a in dict.fromkeys(rm2):
        orig = shown.get(a, a)
        hit = ages.get(norm_age(a))
        match.append(("행", f"{sex} · {orig}", hit and f"{sex} · {hit}",
                      "연결 안 됨 → 빈칸" if not hit else ("매핑표 '행 이름'" if orig != a else "같은 글자 (기호·띄어쓰기 무시)")))
    for it in dict.fromkeys(i for _, _, i in cm2):
        orig = shown.get(it, it)
        hit = items.get(k_norm(it)) or next((v for k, v in items.items() if k.startswith(k_norm(it))), None)
        amb = sum(1 for k in items if k.startswith(k_norm(it))) > 1 and k_norm(it) not in items
        match.append(("열", orig, None if amb else hit,
                      "연결 안 됨 → 빈칸 (원자료 후보 2개 이상)" if amb else "연결 안 됨 → 빈칸" if not hit else
                      ("매핑표 '행 이름'" if orig != it else "같은 글자 (기호·띄어쓰기 무시)")))
    diag["match"] = match
    diag["source"] = sorted({(sp[0], sp[1]) for sp in d["src"].dropna().unique()}) if "src" in d.columns else []
    return n


def ready_tables():
    """SDC 가 아닌 자료(KOSIS 고용·청년이동, 인구이동) → {시트 번호: (자료 이름, {시군구: 내용}, 채우는 함수)}"""
    ready = {}
    for key, by in kosis.employment(DATA).items():
        ready[key] = ("KOSIS 고용 자료", by, fill_rows)
    idong = kosis.idong(DATA)
    for key, kind in (("2-1-1", "전입"), ("2-1-2", "전출")):
        by = {reg: v[kind] for reg, v in idong.items() if kind in v}
        if by:
            ready[key] = (f"인구이동 자료({kind})", by, fill_idong)
    mig = kosis.youth_migration(DATA)
    if mig is not None:
        def fill_mig(t, region, trace, diag):
            return fill_mig_sheet(t, mig, region, trace, diag)
        ready["3-3"] = ("KOSIS 청년이동 자료", {r: r for r in mig.region.unique()}, fill_mig)
    return ready


def _rel(path):
    try:
        return str(Path(path).relative_to(DATA))
    except ValueError:
        return Path(path).name


def match_rows(sheet, diag):
    """diag 의 매칭 기록 → 매칭내역 시트 행들 (원자료 파일·시트 함께)"""
    src = diag.get("source") or [("", "")]
    files = ", ".join(dict.fromkeys(_rel(f) for f, _ in src if f))
    sheets = ", ".join(dict.fromkeys(s for _, s in src if s))
    return [(sheet, kind, mine, theirs if theirs is not None else "(없음)", how, files, sheets)
            for kind, mine, theirs, how in diag.get("match", [])]


def write_matches(ws, rows):
    """매칭내역 시트: 틀의 행·열 이름이 원자료의 어떤 이름과 짝지어졌는지 (나중에 확인용)"""
    ws.append(("결과 시트", "구분", "통계표 틀의 항목명", "↔ 원자료의 항목명", "연결 방법", "원자료 파일 (data\\ 기준)", "원자료 시트"))
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append(r)
        if str(r[4]).startswith("연결 안 됨"):
            for c in ws[ws.max_row]:
                c.font = Font(color="C00000")
    for col, w in zip("ABCDEFG", (34, 6, 40, 40, 28, 60, 16)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{max(ws.max_row, 2)}"


def diag_notes(sheet, diag):
    """짝을 못 찾은 틀 행·열 → 시연안내 문구 (매핑표에 무엇을 적으면 되는지 함께)"""
    out = []
    for kind, mine, theirs in (("행", "rows", "data_rows"), ("열", "cols", "data_cols")):
        miss = [x for x in diag.get(mine, []) if x]
        if not miss:
            continue
        extra = [x for x in diag.get(theirs, []) if x]
        hint = (f" / 원자료에만 있는 항목명: {', '.join(map(str, extra[:8]))}{' …' if len(extra) > 8 else ''}"
                f" → 같은 뜻이면 매핑표 '행 이름' 시트에 '통계표 틀 항목명 → 원자료 항목명' 한 줄 추가" if extra
                else " / 자료에 대응하는 이름이 없음 (틀과 자료 구성이 다름)")
        out.append(f"[확인 필요] {sheet}: 통계표 틀의 {kind} 항목명 {', '.join(map(str, miss))} 을(를) 원자료에서 못 찾아 빈칸{hint}")
    return out


def _same(a, b):
    try:
        return abs(float(a) - float(b)) < 1e-9
    except (TypeError, ValueError):
        return str(a).strip() == str(b).strip()


def check_sources(trace):
    """원자료 대조: 결과 칸마다 기록해 둔 원자료 위치를 다시 열어 값이 같은지 확인
    → dict(summary=시연안내 문구, rows=[(결과 시트, 결과 칸, 값, 파일, 시트, 칸, 원자료 값, 대조)])"""
    books, rows, cnt = {}, [], {"일치": 0, "결측→빈칸": 0, "비식별(*)": 0, "불일치": 0, "출처 없음": 0}
    for sheet, cell, v, src in trace:
        if not src:
            rows.append((sheet, cell, v, "", "", "", "", "출처 없음")); cnt["출처 없음"] += 1
            continue
        path, s_name, s_cell = src
        if path not in books:
            books[path] = load_workbook(path, data_only=True)
        raw = books[path][s_name][s_cell].value
        if _same(raw, v):
            res = "일치"
        elif v in (None, "") and str(raw or "").strip() in ("", "."):
            res = "결측→빈칸"           # 원자료 '.'(SAS 결측)·빈칸은 빈칸으로 둠
        elif v == "*":
            res = "비식별(*)"          # 원자료 숫자를 규칙에 따라 * 로 가림
        else:
            res = "불일치"
        cnt[res] += 1
        try:
            shown = str(Path(path).relative_to(DATA))
        except ValueError:
            shown = Path(path).name
        rows.append((sheet, cell, v, shown, s_name, s_cell, raw, res))
    total = len(trace)
    summary = (f"원자료 대조: 입력한 {total}칸을 원자료 파일의 해당 위치와 다시 비교 → 일치 {cnt['일치']}칸"
               + (f", 원자료 결측(.)이라 빈칸 {cnt['결측→빈칸']}칸" if cnt["결측→빈칸"] else "")
               + (f", 비식별(*) 처리 {cnt['비식별(*)']}칸" if cnt["비식별(*)"] else "")
               + (f", 불일치 {cnt['불일치']}칸" if cnt["불일치"] else "")
               + (f", 출처 없음 {cnt['출처 없음']}칸" if cnt["출처 없음"] else "")
               + " (칸별 출처는 '자료출처' 시트)")
    if cnt["불일치"] or cnt["출처 없음"]:
        summary = "[확인 필요] " + summary
    return dict(summary=summary, rows=rows, count=cnt)


def write_sources(ws, rows):
    """자료출처 시트: 결과 칸 하나에 한 줄 — 어느 원자료 파일·시트·칸에서 왔는지"""
    head = ("결과 시트", "결과 칸", "입력 값", "원자료 파일 (data\ 기준)", "원자료 시트", "원자료 칸", "원자료 값", "대조")
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append(r)
        if r[-1] in ("불일치", "출처 없음"):
            ws.cell(ws.max_row, 8).font = Font(bold=True, color="C00000")
    for col, w in zip("ABCDEFGH", (34, 9, 10, 70, 16, 10, 10, 10)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{max(ws.max_row, 2)}"


def make_one(package, org, out):
    tmpl = DATA / "통계표틀.xlsx"
    sdc_files = kosis.sdc_inputs(DATA)
    recs = read_sdc(*sdc_files) if sdc_files else []
    ready = ready_tables()
    notes = []
    if not tmpl.exists():                      # 틀이 없으면 안내 문구만
        wb = Workbook(); ws = wb.active; ws.title = f"{package} 현황"
        ws["A1"] = f"{org} {package} (data/에 통계표틀.xlsx 를 넣으면 실제 틀로 생성)"
        wb.save(out); return "틀 파일 없음 → 빈 파일"
    wb = load_workbook(tmpl)
    prefixes = tuple(prefix_of(p) for p in package.split("·"))   # 여러 패키지면 '사업체·청년' → 1-, 3- 시트 모두
    keep = [n for n in wb.sheetnames if n.startswith(prefixes)]
    for n in wb.sheetnames:
        if n not in keep and n != "목차": del wb[n]
    real = 0
    unmatched, nodata = [], []                 # 기관명 매칭 실패 / 자료 없음 → 빈칸으로 둔 시트
    trace = []                                 # (결과 시트, 결과 칸, 값, (원자료 파일, 시트, 칸)) — 자료출처 시트·원자료 대조용
    matches = []                               # (결과 시트, 행/열, 통계표 틀 항목명, 원자료 항목명, 연결 방법, 원자료 파일, 원자료 시트) — 매칭내역 시트
    known = list(dict.fromkeys([r["region"] for r in recs] + [r for _, by, _ in ready.values() for r in by]))
    org_known = bool(pick_regions(org, known))   # 다른 자료에서는 이 기관을 찾았는가

    def no_match(sheet, what, have):
        if org_known:                              # 이름은 맞는데 이 자료에만 그 시군구가 없음
            return f"{sheet}: {what}에 '{org}' 자료가 없어 빈칸으로 둠 (자료가 있는 시군구: {', '.join(have)})"
        return (f"{sheet}: 기관명 '{org}'이(가) {what}의 시군구와 맞지 않아 빈칸으로 둠 (자료가 있는 시군구: {', '.join(have)})"
                " → 매핑표 '기관명' 시트에 등록하면 다음부터 채워짐")
    for ws in wb.worksheets:
        if ws.title == "목차":
            continue
        src = ready.get(sheet_key(ws.title))
        if src:                                            # KOSIS 고용·청년이동, 인구이동 자료
            label, by, fill_fn = src
            have = list(by)
            regions = pick_regions(org, have)
            if regions:
                targets = [(ws, regions[0])] if len(regions) == 1 else split_sheet(wb, ws, regions, sheet_key(ws.title))
                n = 0
                for t, region in targets:
                    diag = {}
                    n += fill_fn(t, by[region], trace, diag)
                    set_title(t, region, sido_of(region))
                    notes += diag_notes(t.title, diag)
                    matches += match_rows(t.title, diag)
                real += n
                notes.append(f"{ws.title}: {label}({', '.join(r for _, r in targets)}) 값 {n}칸 자동 입력.")
                if fill_fn is fill_idong:
                    notes.append(f"[확인 필요] {ws.title}: 5 미만 값은 자동으로 '*' 처리함. "
                                 "합계로 역산되는 '연관 항목' 추가 비식별은 담당자가 확인할 것")
                continue
            unmatched.append(no_match(ws.title, label, have))
            if isinstance(ws["A1"].value, str):
                ws["A1"].value = ws["A1"].value.replace("전남광주통합특별시 서구", org_title(org))
            continue
        found = match_sheet(ws, recs) if recs else None    # 이 시트에 맞는 SDC 표를 자동으로 찾음
        if found:                                          # SDC 자료 → 시군구마다 시트 (1곳이면 원래 시트)
            kind, mode, _ = found
            key = sheet_key(ws.title)
            sub = [r for r in recs if kind_of(r["title"]) == kind]
            have = list(dict.fromkeys(r["region"] for r in sub))
            regions = pick_regions(org, have)
            if regions:
                targets = [(ws, regions[0])] if len(regions) == 1 else split_sheet(wb, ws, regions, key)
                n = 0
                for t, region in targets:
                    rr = [r for r in sub if r["region"] == region]
                    if mode == "list":
                        g = read_sanggwon(rr)[region]
                        fill_sanggwon(t, region, g, trace=trace)
                        alias = mapping.load()["name_alias"]
                        nos = lambda x: re.sub(r"\s+", "", str(x))
                        raw_names = {nos(r["item"]): r["item"] for r in rr if r["item"] != "All"}
                        rows_m = []
                        for nm in g["names"]:               # 표의 이름 하나에 연도별 원래 이름이 여럿일 수 있음
                            raws = [v for k, v in raw_names.items() if nos(alias.get(k, v)) == nm]
                            rows_m.append(("행", g["disp"].get(nm, nm), " / ".join(raws) or nm,
                                           "매핑표 '시장·상권 이름'" if any(nos(v) in alias for v in raws) else "원자료 항목명 그대로"))
                        matches += match_rows(t.title, dict(
                            match=rows_m, source=sorted({(r["src"][0], r["src"][1]) for r in rr if r.get("src")})))
                        n += sum(1 for row in t.iter_rows(min_row=5, min_col=3) for c in row if c.value not in (None, ""))
                    else:
                        add_other_sex_row(t, rr)
                        diag = {}
                        n += fill_grid(t, rr, trace, diag)[0]
                        notes += diag_notes(t.title, diag)
                        matches += match_rows(t.title, diag)
                        set_title(t, region, sido_of(region))
                real += n
                notes.append(f"{ws.title}: SDC '{kind}' 표({', '.join(r for _, r in targets)}) 값 {n}칸 자동 입력.")
                continue
            unmatched.append(no_match(ws.title, f"SDC '{kind}' 자료", have))
        else:
            nodata.append(ws.title)
        # 빈칸으로 두는 시트: 제목의 지역명만 신청 기관명으로
        if isinstance(ws["A1"].value, str):
            ws["A1"].value = ws["A1"].value.replace("전남광주통합특별시 서구", org_title(org))
    notes += [f"[확인 필요] {u}" for u in unmatched]
    if nodata:
        notes.append(f"[확인 필요] 자료 없음 → 시트 전체 빈칸: {', '.join(nodata)} "
                     "(data\\ 에 해당 자료 파일이 있는지 확인. 넣으면 다음부터 채워짐)")
    build_toc(wb, package.split("·"), toc_title(org, pick_regions(org, known)))
    checked = check_sources(trace)
    notes.append(checked["summary"])
    ns = wb.create_sheet("시연안내")
    ns["A1"] = f"{org} · {package} 패키지 산출물 안내"; ns["A1"].font = Font(bold=True, size=13)
    for i, t in enumerate(notes, 3):
        c = ns.cell(i, 1, "· " + t)
        if t.startswith("[확인 필요]"): c.font = Font(bold=True, color="C00000")
    ns.column_dimensions["A"].width = 110
    write_matches(wb.create_sheet("매칭내역"), matches)
    write_sources(wb.create_sheet("자료출처"), checked["rows"])
    wb.save(out)
    how = f"틀 {len(keep)}개 시트 · 실데이터 {real}칸"
    if nodata:
        how += f" · 자료 없는 {len(nodata)}개 시트는 빈칸"
    if unmatched:
        how += f" · ⚠ 기관 자료 없음·매칭 실패로 빈칸 {len(unmatched)}개 시트 (시연안내 시트 참고)"
    return how


def split_org(org, regions):
    """기관명 → 파일 하나씩 만들 기관 목록
    '전주, 군산' → ['전주', '군산'] / '전북' → 전북 시군구 전부 / '전주시' → ['전주시']"""
    alias = mapping.load()["org_alias"]
    out = []
    for p in (p.strip() for p in re.split(r"[,，/、·]+|\s및\s", org)):
        o = re.sub(r"\s+", "", p)
        if o in AREA and o not in alias:        # 시도 이름뿐 → 그 시도의 시군구마다
            out += [f"{sido_of(r)} {r}" for r in regions if AREA[o](r)]
        elif p:
            out.append(p)
    return list(dict.fromkeys(out)) or [org]


def all_regions():
    """SDC 자료 + KOSIS·인구이동 자료에 있는 시군구 전부"""
    sdc_files = kosis.sdc_inputs(DATA)
    regions = [r["region"] for r in read_sdc(*sdc_files)] if sdc_files else []
    regions += [r for _, by, _ in ready_tables().values() for r in by]
    return list(dict.fromkeys(regions))


_LOCK = threading.Lock()   # 승인·재생성이 동시에 들어와도 한 건씩 차례로 만듦


def make_report(package, org, out):
    with _LOCK:
        return _make_report(package, org, out)


def _make_report(package, org, out):
    """시군구마다 엑셀 파일 하나. 1곳이면 out(.xlsx) 그대로, 여러 곳이면 out 을 .zip 으로 바꿔 묶음
    → (생성 결과 안내, 실제 저장 경로)"""
    orgs = split_org(org, all_regions())
    out = Path(out)
    # 메모리에서 다 만든 뒤 임시 파일 → 한 번에 교체 (재생성이 동시에 두 번 눌려도 파일이 깨지지 않게)
    if len(orgs) == 1:
        dest, buf = out.with_suffix(".xlsx"), io.BytesIO()
        how = make_one(package, orgs[0], buf)
    else:
        dest, buf, hows = out.with_suffix(".zip"), io.BytesIO(), []
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for o in orgs:
                part = io.BytesIO()
                hows.append(f"{o}: {make_one(package, o, part)}")
                z.writestr(f"{o.replace(' ', '_')}_{package}_통계표.xlsx", part.getvalue())
        how = f"시군구 {len(orgs)}곳 → 파일 {len(orgs)}개(zip) / " + " / ".join(hows)
    fd, tmp = tempfile.mkstemp(dir=dest.parent, suffix=".tmp")
    with os.fdopen(fd, "wb") as f:
        f.write(buf.getvalue())
    os.replace(tmp, dest)
    return how, str(dest)


def read_report(path):
    """만든 통계표(xlsx, 또는 zip 안의 xlsx들)의 '시연안내'·'자료출처'를 읽어 화면용으로 정리
    → [dict(name, fills=[(시트, 자료, 칸 수)], warnings=[문구], check=원자료 대조 문구, counts={대조 결과: 칸 수},
            matches={시트: [매칭내역 행…]})]"""
    if str(path).endswith(".zip"):
        with zipfile.ZipFile(path) as z:
            books = [(n, io.BytesIO(z.read(n))) for n in z.namelist() if n.endswith(".xlsx")]
    else:
        books = [(Path(path).name, path)]
    out = []
    for name, f in books:
        wb = load_workbook(f, read_only=True)
        fills, warnings, check = [], [], ""
        if "시연안내" in wb.sheetnames:
            for (v,) in wb["시연안내"].iter_rows(min_col=1, max_col=1, values_only=True):
                if not isinstance(v, str) or not v.startswith("· "):
                    continue
                t = v[2:]
                if "원자료 대조" in t:
                    check = t.replace("[확인 필요] ", "")
                    continue
                m = re.match(r"(.+?): (.+)\(([^()]+)\) 값 (\d+)칸 자동 입력", t)   # 자료 이름에 괄호가 있어도 마지막 (시군구)만 떼어냄
                if m:
                    fills.append((m.group(1), m.group(2), int(m.group(4))))
                elif t.startswith("[확인 필요]"):
                    warnings.append(t.replace("[확인 필요] ", ""))
        matches = []
        legacy = "매칭내역" not in wb.sheetnames   # 점검 기능 이전 버전으로 만든 파일
        if "매칭내역" in wb.sheetnames:
            matches = [tuple(r) for r in wb["매칭내역"].iter_rows(min_row=2, values_only=True) if r[0]]
        counts = {}
        if "자료출처" in wb.sheetnames:
            for row in wb["자료출처"].iter_rows(min_row=2, min_col=8, max_col=8, values_only=True):
                counts[row[0]] = counts.get(row[0], 0) + 1
        wb.close()
        by_sheet = {}
        for m in matches:
            by_sheet.setdefault(m[0], []).append(m)
        out.append(dict(name=name, fills=fills, warnings=warnings, check=check, counts=counts, matches=by_sheet, legacy=legacy))
    return out
