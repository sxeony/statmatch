"""
전통시장·지역상권 현황: SDC 자료(연도별 블록) → 통계표 틀(연도 가로 배치) 자동 입력

SDC 자료 예) 시트 안 어디에 있든 (읽기는 sdc.py 가 담당: 병합으로 한 줄 밀린 값도 바로잡음)
    나주시, 2022년 지역상권 현황
              N   종사자수  매출액
    All    5507    7038   1881470
    TDAR_NM  673    587    221415     ← 분류 이름 행 (값은 아래 첫 상권 것)
    나주시외터미널
    ...
틀 예) 1-2. 전남광주통합특별시 OO시 지역상권 현황
    '합계' 행 아래에 상권 행이 오고, 그 아래 ※ 주석

사용: groups = read_raw(레코드) → fill_sanggwon(시트, 시군구, groups[시군구])
"""
import re
from copy import copy

import openpyxl

import mapping

METRIC = {"N": "사업체수", "종사자수": "종사자수", "매출액": "매출액"}
METRICS = ["사업체수", "종사자수", "매출액"]
# 서비스 대상 시도 (목록에 없는 시군구는 전남광주통합특별시)
SIDO = {**{n: "전북특별자치도" for n in "전주시 군산시 익산시 정읍시 남원시 김제시 완주군 진안군 무주군 장수군 임실군 순창군 고창군 부안군".split()},
        **{n: "제주특별자치도" for n in "제주시 서귀포시".split()}}


def sido_of(region):
    return SIDO.get(region.split()[0], "전남광주통합특별시")  # '전주시 덕진구' → 전주시 기준


def norm(s):
    """'중흥1차아파트 정류장' → '중흥1차아파트정류장' (연도마다 띄어쓰기가 달라도 같은 상권으로 인식)"""
    return re.sub(r"\s+", "", str(s))


# ───────────────────────── 1. 원자료 → 시군구별 묶음 ─────────────────────────
def read_raw(recs):
    """sdc.read_sdc 레코드(한 종류: 전통시장 또는 지역상권) → {시군구: dict(years, names, data, disp)}
      data[(상권, 연도, 지표)] = 값 / disp[상권] = 표에 쓸 이름 (가장 최근 연도의 원래 표기)
    """
    out = {}
    alias = mapping.load()["name_alias"]  # 시장·상권 이름 보정 (data/매핑표.xlsx)
    for r in recs:
        if r["col"] not in METRIC or r["year"] is None:
            continue
        g = out.setdefault(r["region"], {"data": {}, "seen": {}, "src": {}})
        item = alias.get(norm(r["item"]), r["item"])
        name = "합계" if item == "All" else norm(item)
        if name != "합계" and r["year"] >= g["seen"].get(name, (0, ""))[0]:
            g["seen"][name] = (r["year"], item)  # 연도마다 띄어쓰기가 다르면 최근 연도 표기를 사용
        g["data"][(name, r["year"], METRIC[r["col"]])] = r["value"]
        g["src"][(name, r["year"], METRIC[r["col"]])] = r.get("src")

    for g in out.values():
        g["years"] = sorted({k[1] for k in g["data"]})
        g["names"] = sorted({k[0] for k in g["data"]} - {"합계"})  # 가나다순 (틀과 같은 순서)
        g["disp"] = {n: v for n, (_, v) in g.pop("seen").items()}
    return out


def mask_small(data, years, names, limit=3):
    """사업체 3 미만이면 해당 상권·연도의 세 값을 모두 * 처리 (원자료에 이미 *가 있으면 그대로)"""
    for n in names:
        for y in years:
            v = data.get((n, y, "사업체수"))
            if isinstance(v, (int, float)) and v < limit:
                for m in METRICS:
                    data[(n, y, m)] = "*"


# ───────────────────────── 2. 틀 위치 찾기 ─────────────────────────
def find_layout(ws):
    total_row = region_col = None
    for row in ws.iter_rows():
        for c in row:
            if str(c.value or "").strip() == "합계":
                total_row, region_col = c.row, c.column
                break
        if total_row:
            break
    name_col = region_col + 1

    # 연도 머리글 행: '2022년' 같은 셀들
    year_cells = [c for row in ws.iter_rows(max_row=total_row - 1) for c in row
                  if re.fullmatch(r"\d{4}년", str(c.value or "").strip())]
    year_row = year_cells[0].row
    slots = []  # 각 연도 칸의 [사업체수, 종사자수, 매출액] 열 번호
    for yc in sorted(year_cells, key=lambda c: c.column):
        mcols = {}
        for cc in range(yc.column, yc.column + 6):
            lab = str(ws.cell(year_row + 1, cc).value or "").strip()
            if lab in METRICS and lab not in mcols:
                mcols[lab] = cc
            if len(mcols) == 3:
                break
        slots.append((yc, [mcols[m] for m in METRICS]))

    # 상권 행: 합계 바로 아래부터, 상권명 칸이 비어 있지 않은 행까지
    body_start = total_row + 1
    body_end = body_start
    while ws.cell(body_end + 1, name_col).value not in (None, ""):
        body_end += 1
    return dict(total_row=total_row, region_col=region_col, name_col=name_col,
                slots=slots, body_start=body_start, body_end=body_end)


# ───────────────────── 3. 행 개수 맞추기 (병합 보정) ─────────────────────
def resize_body(ws, start, end, n_new):
    n_old = end - start + 1
    diff = n_new - n_old
    max_col = ws.max_column

    # 기준 서식 = 첫 상권 행
    style = {c: copy(ws.cell(start, c)._style) for c in range(1, max_col + 1)}
    height = ws.row_dimensions[start].height

    # 본문·아래쪽 병합을 풀어 두었다가 다시 걸어야 행 삽입/삭제 때 꼬이지 않음
    below = []
    for mr in list(ws.merged_cells.ranges):
        if mr.max_row >= start:
            ws.unmerge_cells(str(mr))
            if mr.min_row > end:  # 주석 등 아래쪽 병합은 위치만 옮겨서 복원
                below.append(mr.coord)

    if diff > 0:
        ws.insert_rows(end + 1, diff)
    elif diff < 0:
        ws.delete_rows(start + n_new, -diff)

    for coord in below:
        mr = openpyxl.worksheet.cell_range.CellRange(coord)
        mr.shift(row_shift=diff)
        ws.merge_cells(mr.coord)

    for r in range(start, start + n_new):
        ws.row_dimensions[r].height = height
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell._style = copy(style[c])
            cell.value = None


# ───────────────────────── 4. 입력 ─────────────────────────
def fill_sanggwon(ws, region, g, apply_mask=True, trace=None):
    """read_raw 결과 중 한 시군구(g)를 틀 시트(ws)에 입력 (trace: 결과 칸 ↔ 원자료 위치 기록)"""
    years, names, data = g["years"], g["names"], dict(g["data"])
    if apply_mask:
        mask_small(data, years, names)

    L = find_layout(ws)
    resize_body(ws, L["body_start"], L["body_end"], len(names))

    # 제목의 지역명 교체: '1-2. 전남광주통합특별시 서구 …' → '1-2. 전북특별자치도 군산시 …'
    sido = sido_of(region)
    for row in ws.iter_rows(max_row=3):
        for c in row:
            if isinstance(c.value, str) and re.match(r"\d+-\d+\.", c.value):
                c.value = re.sub(r"\S+(특별시|광역시|특별자치도|도)\s+\S+", f"{sido} {region}", c.value, count=1)

    # 틀의 연도 칸 수만큼 최근 연도를 오른쪽부터 배치
    # (틀 3칸, 자료 4년 → 최근 3년 / 자료 2년 → 앞 칸은 이전 연도 이름만 달고 빈칸)
    k = len(L["slots"])
    use_years = years[-k:]
    slot_years = list(range(use_years[0] - (k - len(use_years)), use_years[0])) + use_years
    for (ycell, mcols), y in zip(L["slots"], slot_years):
        ycell.value = f"{y}년"
        if y not in use_years:
            continue
        for m, cc in zip(METRICS, mcols):
            for row, n in [(L["total_row"], "합계")] + [(L["body_start"] + i, n) for i, n in enumerate(names)]:
                v = data.get((n, y, m))                     # 그 해에 없으면 빈칸
                ws.cell(row, cc).value = v
                if trace is not None and v not in (None, ""):
                    trace.append((ws.title, ws.cell(row, cc).coordinate, v, g.get("src", {}).get((n, y, m))))

    for i, n in enumerate(names):
        ws.cell(L["body_start"] + i, L["name_col"]).value = g["disp"].get(n, n)

    # 시군구 칸 세로 병합
    rc, s, e = L["region_col"], L["body_start"], L["body_start"] + len(names) - 1
    ws.cell(s, rc).value = region
    if e > s:
        ws.merge_cells(start_row=s, start_column=rc, end_row=e, end_column=rc)
    return region, use_years, names
