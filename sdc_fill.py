"""sdc.py 로 읽은 표준 긴 표 → 통계표 틀 시트 입력

틀 시트마다 맞는 SDC 표는 자동으로 고르고(match_sheet: 미리 넣어 보고 가장 많이 채워지는 표),
행·열은 틀의 머리글 글자를 SDC 항목 글자와 맞춰서 찾는다.
    행: 합계↔All, (성별)남자↔1, 여자↔2, 그 외↔9, 30~39세↔'2 30-39', A. 농업…↔A
    열: 연도(2023년↔2023), 월(7월↔202507), 항목(2천만미만↔'1 2천미만', 상시근로자↔'1 상시')
틀에는 있지만 SDC 자료에 없는 연도·항목 칸은 빈칸으로 둔다 (숨기지 않음).
"""
import re
from copy import copy

import mapping
from fill_template import merged_value

# 행 이름·구역·합계 열 대응은 data/매핑표.xlsx (mapping.py) 에서 읽음


def sheet_key(title):
    m = re.match(r"(\d+(?:-\d+)+)", title)
    return m.group(1) if m else None


def norm(s):
    """'2 30-39'→'30~39', '30~39세'→'30~39', '1 29세 이하'→'29이하', '2천만미만'→'2천미만'"""
    s = str(s).strip()
    s = re.sub(r"^\d+\s+(?=\S)", "", s)  # 앞 코드번호 ('2 30-39' → '30-39', '1' 은 그대로)
    s = s.replace("천만", "천").replace("-", "~").replace("*", "")
    return re.sub(r"[\s세]", "", s)


def _match(target, cands):
    """target(틀 글자)에 맞는 SDC 글자: 정확히 같음 → 틀이 SDC로 시작(유일할 때)"""
    t = norm(target)
    exact = [c for c in cands if norm(c) == t]
    if exact:
        return exact[0]
    pre = [c for c in cands if norm(c) and t.startswith(norm(c))]
    if len(pre) == 1:
        return pre[0]
    if t in OTHER_WORDS and "9999" in cands:   # SAS 의 '그 외' 코드
        return "9999"
    return None


OTHER_WORDS = {"기타", "그외", "그외연령"}


# ───────────────────────── 틀 구조 읽기 ─────────────────────────
def layout(ws):
    """구분 머리글 위치, 행 이름 열, 값 열별 (연, 월, 항목), 자료 행 범위"""
    head = next(r for r in range(1, 10) if merged_value(ws, r, 1) == "구분")
    first = next(r for r in range(head + 1, ws.max_row + 1)
                 if merged_value(ws, r, 1) not in (None, "구분"))
    year_col = next(c for c in range(2, ws.max_column + 1)
                    if re.search(r"20\d{2}", str(merged_value(ws, head, c) or "")))
    label_cols = list(range(1, year_col))
    top = {}  # (행, 열) → 병합 범위 왼쪽 위
    for mr in ws.merged_cells.ranges:
        for r in range(mr.min_row, mr.max_row + 1):
            for c in range(mr.min_col, mr.max_col + 1):
                top[(r, c)] = (mr.min_row, mr.min_col)

    cols = {}
    year_anchor = base_year = group = prev_month = None
    offset = 0
    for c in range(year_col, ws.max_column + 1):
        y = re.search(r"(20\d{2})", str(merged_value(ws, head, c) or ""))
        month, cat, parents = None, None, []
        for r in range(head + 1, first):
            t = merged_value(ws, r, c)
            if t is None or str(t).strip() == "":
                continue
            t = str(t).strip()
            mm = re.fullmatch(r"(\d{1,2})월?", t)   # '7월' 또는 숫자만 '7'
            if mm and 1 <= int(mm.group(1)) <= 12:
                month = int(mm.group(1))
            else:
                cat = t
                if month is None:  # 월 머리글보다 위에 있는 칸(예: 신규/폐업) = 표 묶음 구분
                    parents.append(top.get((r, c), (r, c)))
        if y:  # 연도 머리글 칸이 새로 시작 (병합 없이 첫 칸에만 쓴 틀은 다음 연도 칸까지 이어 씀)
            anchor = top.get((head, c), (head, c))
            if anchor != year_anchor:
                year_anchor, base_year = anchor, int(y.group(1))
        elif base_year is None or (month is None and cat is None):
            continue
        # 월별 틀: 같은 연도 머리글·같은 표 묶음 안에서 12월→1월로 넘어가면 연도 +1
        #  (틀의 '2025년' 병합이 1월 칸까지 덮여 있는 경우 대비. 나란히 놓인 신규 1~12월·폐업 1~12월은 따로 계산)
        key = (year_anchor, tuple(parents))
        if key != group:
            group, offset, prev_month = key, 0, None
        if month is not None:
            if prev_month is not None and month < prev_month:
                offset += 1
            prev_month = month
        cols[c] = (base_year + offset, month, cat)
    rows = {}
    for r in range(first, ws.max_row + 1):
        label = merged_value(ws, r, label_cols[-1])
        if label is None or str(label).startswith(("※", "*")):
            continue
        section = merged_value(ws, r, 1) if len(label_cols) > 1 else None
        rows[r] = (str(section).strip() if section else None, str(label).strip())
    return dict(head=head, first=first, label_cols=label_cols, cols=cols, rows=rows)


# ───────────────────────── 입력 ─────────────────────────
def plan_grid(ws, recs, L=None, srcs=None, diag=None):
    """recs 를 틀에 넣는다면 어느 칸에 무엇이 들어가는지 계산만 함 → ({(행, 열): 값}, 못 찾은 칸, 틀 구조)
    srcs(dict)를 주면 {(행, 열): 원자료 위치} 도 채움
    diag(dict)를 주면 짝을 못 찾은 틀 행·열 이름과 자료에만 있는 항목을 담음 (매핑표 안내용)"""
    L = L or layout(ws)
    M = mapping.load()
    idx = {}
    for r in recs:
        idx[(r["year"], r["month"], r["rclass"], r["item"], r["col"])] = r
    items = {(r["rclass"], r["item"]) for r in recs}
    rcols = {r["col"] for r in recs}

    def row_key(section, label):
        target = M["row_alias"].get(label, label)
        m = re.match(r"^([A-Z])\.", label)  # 'A. 농업, 임업 및 어업' → 'A'
        if m:
            target = m.group(1)
        if target == "All":
            return ("", "All")
        pool = [(c, i) for c, i in items if c and (section not in M["section"] or c in M["section"][section])]
        if target in ("1", "2", "9"):  # 코드값은 정확히 같은 것만
            hit = [(c, i) for c, i in pool if i == target]
            return hit[0] if len(hit) == 1 else None
        got = _match(target, [i for _, i in pool])
        return next((ci for ci in pool if ci[1] == got), None) if got else None

    def col_key(cat):
        if cat is None:
            return "N" if "N" in rcols else None
        if cat in M["total_cols"]:
            return "All"
        target = M["row_alias"].get(cat, cat)      # 매핑표 '행 이름'은 열 머리글에도 적용
        return _match(target, [c for c in rcols if c not in ("All", "N")])

    cells, missing = {}, []
    rk = {r: row_key(*v) for r, v in L["rows"].items()}
    ck = {c: col_key(v[2]) for c, v in L["cols"].items()}
    if diag is not None:
        used_items, used_cols = {k for k in rk.values() if k}, {k for k in ck.values() if k}
        diag["rows"] = list(dict.fromkeys(L["rows"][r][1] for r, k in rk.items() if k is None))
        diag["cols"] = list(dict.fromkeys(L["cols"][c][2] for c, k in ck.items() if k is None and L["cols"][c][2]))
        diag["data_rows"] = sorted({i for c, i in items if c and (c, i) not in used_items and i != "All"})
        diag["data_cols"] = sorted(c for c in rcols - used_cols if c not in ("All", "N"))
        alias = M["row_alias"]

        def how(label, got, total=False):
            if got is None:
                return "연결 안 됨 → 빈칸"
            if total:
                return "매핑표 '합계 열'"
            if label in alias:
                return "매핑표 '행 이름'"
            if got == "9999":
                return "자동 (그 외 코드 9999)"
            return "같은 글자" if norm(label) == norm(got) else "자동 (비슷한 글자·코드)"
        match = []
        for r, k in rk.items():
            sec, lab = L["rows"][r]
            shown = None if k is None else (k[1] + (f" [{k[0]}]" if k[0] else ""))
            match.append(("행", f"{sec} · {lab}" if sec and sec != lab else lab, shown,
                          "산업 코드 (A. → A)" if k and re.match(r"^[A-Z]\.", lab) else how(lab, k and k[1])))
        for c, k in ck.items():
            cat = L["cols"][c][2]
            if cat is None:
                continue
            match.append(("열", cat, k, how(cat, k, total=cat in M["total_cols"])))
        diag["match"] = list(dict.fromkeys(match))
        diag["source"] = sorted({(r["src"][0], r["src"][1]) for r in recs if r.get("src")})
    for r, key in rk.items():
        for c, (y, m, cat) in L["cols"].items():
            if key is None or ck[c] is None:
                missing.append((L["rows"][r], (y, m, cat), "행 이름 없음" if key is None else "열 이름 없음"))
                continue
            k = (y, m, key[0], key[1], ck[c])
            if k not in idx:
                missing.append((L["rows"][r], (y, m, cat), "연도·월 없음"))
                continue
            cells[(r, c)] = idx[k]["value"]
            if srcs is not None:
                srcs[(r, c)] = idx[k].get("src")
    return cells, missing, L


def fill_grid(ws, recs, trace=None, diag=None):
    """한 시군구의 레코드(recs)를 틀 시트에 입력 → (입력 칸 수, 못 찾은 칸 목록)
    trace(list)를 주면 (결과 시트, 결과 칸, 값, 원자료 위치) 를 덧붙임"""
    srcs = {}
    cells, missing, L = plan_grid(ws, recs, srcs=srcs, diag=diag)
    for (r, c), v in cells.items():
        ws.cell(r, c).value = v
        if trace is not None:
            trace.append((ws.title, ws.cell(r, c).coordinate, v, srcs.get((r, c))))
    # 자료가 없는 연도·항목 칸은 숨기지 않고 빈칸 그대로 둠
    return len(cells), missing


# ───────────────────────── 시트 ↔ SDC 표 자동 연결 ─────────────────────────
MIN_COVERAGE = 0.8   # 틀 칸(자료 연도 기준)의 80% 이상이 채워져야 그 표로 인정
METRIC_COLS = {"사업체수": "N", "종사자수": "종사자수", "매출액": "매출액"}


def kind_of(title):
    """SDC 제목에서 연도를 뺀 '표 종류': '2023년 거처종류별 1인가구' → '거처종류별 1인가구'"""
    return re.sub(r"20\d{2}년\s*", "", title).strip()


def _words(text):
    return {w for w in re.split(r"[\s_·,()]+", re.sub(r"^[\d-]+\.\s*", "", text)) if len(w) >= 2}


def title_overlap(sheet_title, kind):
    """틀 시트 이름과 SDC 표 이름에 같이 나오는 낱말 수 (띄어쓰기 무시)"""
    a, b = sheet_title.replace(" ", ""), kind.replace(" ", "")
    return sum(1 for w in _words(sheet_title) if w in b) + sum(1 for w in _words(kind) if w in a)


def coverage(ws, recs, L=None):
    """recs 를 넣었을 때 틀 칸이 얼마나 채워지는지 (자료에 있는 연도의 칸만 분모로)"""
    try:
        cells, _, L = plan_grid(ws, recs, L)
    except (StopIteration, ValueError, IndexError):
        return 0.0  # 표 모양이 아닌 시트
    years = {r["year"] for r in recs}
    total = len(L["rows"]) * sum(1 for y, _, _ in L["cols"].values() if y in years)
    return len(cells) / total if total else 0.0


def _is_list_sheet(L):
    """전통시장·지역상권처럼 열이 사업체수·종사자수·매출액인 시트"""
    return set(METRIC_COLS) <= {cat for _, _, cat in L["cols"].values()}


def match_sheet(ws, recs):
    """틀 시트에 맞는 SDC 표 종류를 자동으로 고름 → (표 종류, 'grid'|'list', 점수) 또는 None

    - 일반 표: 표 종류마다 미리 넣어 보고 가장 많이 채워지는 것 (MIN_COVERAGE 이상)
    - 시장·상권 표: 열(사업체수·종사자수·매출액)이 맞는 표 중 시트 이름과 낱말이 겹치는 것
    """
    try:
        L = layout(ws)  # 틀 구조는 한 번만 읽음
    except (StopIteration, ValueError, IndexError):
        return None     # 표 모양이 아닌 시트
    # 표 종류마다 대표 시군구 하나의 자료로만 시험 (표 모양은 시군구가 달라도 같음)
    by_kind, first = {}, {}
    for r in recs:
        k = kind_of(r["title"])
        if first.setdefault(k, r["region"]) == r["region"]:
            by_kind.setdefault(k, []).append(r)
    # 표 종류 이름이 틀 시트 이름과 같으면 바로 그 표 (청년창업처럼 자료에 없는 칸이 많아 채움 비율이 낮은 표)
    name = re.sub(r"^[\d-]+\.\s*", "", ws.title).strip()
    if name in by_kind:
        return name, "grid", coverage(ws, by_kind[name], L)
    if _is_list_sheet(L):
        cands = [(title_overlap(ws.title, k), k) for k, rr in by_kind.items()
                 if set(METRIC_COLS.values()) <= {r["col"] for r in rr}]
        cands = [c for c in cands if c[0] > 0]
        return (max(cands)[1], "list", max(cands)[0]) if cands else None
    scored = [(coverage(ws, rr, L), title_overlap(ws.title, k), k) for k, rr in by_kind.items()]
    scored = [s for s in scored if s[0] >= MIN_COVERAGE]
    if not scored:
        return None
    cov, _, k = max(scored)
    return k, "grid", cov


def add_other_sex_row(ws, recs):
    """SDC 에 성별 코드 9(그 외) 값이 있는데 틀에 '그 외' 행이 없으면 '여자' 아래에 한 줄 추가"""
    L = layout(ws)
    if ("성별", "그 외") in L["rows"].values():
        return False
    sex = mapping.load()["section"].get("성별", set())
    if not any(r["rclass"] in sex and r["item"] == "9" and r["value"] is not None for r in recs):
        return False
    after = next((r for r, v in L["rows"].items() if v == ("성별", "여자")), None)
    if after is None:
        return False
    at = after + 1
    # 행 삽입 시 병합·행 높이는 openpyxl 이 옮겨 주지 않으므로 직접 옮김
    moved = []
    for mr in list(ws.merged_cells.ranges):
        if mr.max_row >= after:
            ws.unmerge_cells(str(mr))
            moved.append((mr.min_row, mr.min_col, mr.max_row, mr.max_col))
    heights = {r: ws.row_dimensions[r].height for r in range(at, ws.max_row + 1)}
    ws.insert_rows(at)
    for r, h in sorted(heights.items(), reverse=True):
        ws.row_dimensions[r + 1].height = h
    ws.row_dimensions[at].height = ws.row_dimensions[after].height
    for r0, c0, r1, c1 in moved:
        if r0 >= at:
            r0, r1 = r0 + 1, r1 + 1
        elif r1 >= after and c0 == 1:  # '성별' 구역 병합은 새 행까지 늘림
            r1 += 1
        elif r1 >= at:
            r1 += 1
        ws.merge_cells(start_row=r0, start_column=c0, end_row=r1, end_column=c1)
    for c in range(1, ws.max_column + 1):
        ws.cell(at, c)._style = copy(ws.cell(after, c)._style)
    ws.cell(at, L["label_cols"][-1]).value = "그 외"
    return True


def set_title(ws, region, sido):
    """1행 제목의 '전남광주통합특별시 서구' 부분을 '{시도} {시군구}'로"""
    v = ws["A1"].value
    if isinstance(v, str):
        ws["A1"].value = re.sub(r"\S+(특별시|광역시|특별자치도|도)\s+\S+", f"{sido} {region}", v, count=1)
