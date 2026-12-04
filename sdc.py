"""SDC 반출 자료(SAS PROC TABULATE 결과 엑셀) → 표준 긴 표

SDC 자료는 파일마다 모양이 달라 보여도 모두 같은 규칙으로 만들어져 있다.
    나주시(3604), 2023년 거처종류별 1인가구      ← 제목: '시군구, 내용'
              All   거처종류                     ← 열 머리글 (연도·월·항목·N·Sum 등)
                    1 단독주택  2 아파트 ...
    All     21359   10181      8141              ← 행: All
    SD_CD   10453    4625      4056              ← 분류 이름 행 (값은 아래 첫 항목 것: 셀 병합으로 한 줄 위에 표시됨)
    1                                            ← 첫 항목 (값 칸이 위 행과 병합되어 비어 보임)
    2       10906    5556      4085
    age      ...
이 모듈은 모든 시트에서 제목 블록을 찾아, 병합을 풀어 각 값을
    (시군구, 제목, 연도, 월, 행분류, 행항목, 열항목, 값)
한 줄로 바꾼다. 통계표 틀과의 대응은 sdc_fill.py 가 맡는다.
"""
import re
from functools import lru_cache
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

# '나주시(3604), 2023년 …' / '전주시 덕진구, 2022년 …' / '나주시, 개·폐업 사업체수'
TITLE_RE = re.compile(r"^\s*([가-힣]+(?: [가-힣]+)?)\s*(?:\(\d+\))?\s*,\s*(.+)$")
SKIP_HEAD = {"N", "Sum", "CRTR_YR", ""}


def _s(v):
    """문자열로 바꾸고 공백 정리 (SDC 자료에는 줄바꿈 없는 공백   이 섞여 있음)"""
    return "" if v is None else " ".join(str(v).replace(" ", " ").split())


class _Sheet:
    """병합 셀을 고려해 값을 읽는 도우미"""

    def __init__(self, ws):
        self.ws = ws
        self.top = {}  # (행, 열) → 병합 범위의 왼쪽 위 (행, 열)
        for mr in ws.merged_cells.ranges:
            for r in range(mr.min_row, mr.max_row + 1):
                for c in range(mr.min_col, mr.max_col + 1):
                    self.top[(r, c)] = (mr.min_row, mr.min_col)

    def raw(self, r, c):
        return self.ws.cell(r, c).value

    def val(self, r, c):
        return self.ws.cell(*self.top.get((r, c), (r, c))).value

    def coord(self, r, c):
        """값이 실제로 적힌 칸 주소 (병합이면 왼쪽 위) → 'D7'"""
        tr, tc = self.top.get((r, c), (r, c))
        return f"{get_column_letter(tc)}{tr}"

    def merged_from_above(self, r, c):
        """(r, c) 칸이 바로 위 행에서 시작하는 병합에 속하는가 → 위 행이 '분류 이름' 행"""
        t = self.top.get((r, c))
        return t is not None and t[0] == r - 1


# 인식하는 기간 표기 (머리글 칸 하나에 기간만 있을 때)
#   연월: 202405 · 2024-05 · 2024.05 · 2024/05 · 2024.5 · 2024년 5월 · 2024년05월 · 엑셀 날짜(2024-05-01)
#   연도: 2024 · 2024년
PERIOD_PATTERNS = [
    re.compile(r"(20\d{2})(0[1-9]|1[0-2])"),                                         # 202405
    re.compile(r"(20\d{2})\s*[-./]\s*(\d{1,2})(?:\s*[-./]\s*\d{1,2})?(?:\s+[\d:]+)?"),  # 2024-05, 2024.5, 2024-05-01 00:00:00
    re.compile(r"(20\d{2})\s*년\s*(\d{1,2})\s*월"),                                  # 2024년 5월
    re.compile(r"(20\d{2})\s*년?"),                                                  # 2024, 2024년
]


def parse_period(t):
    """머리글 글자 → (연, 월) / (연, None) / None(기간 아님)"""
    for i, pat in enumerate(PERIOD_PATTERNS):
        m = pat.fullmatch(t)
        if m:
            month = int(m.group(2)) if i < 3 else None
            if month is not None and not 1 <= month <= 12:
                return None
            return int(m.group(1)), month
    return None


def _year_month(tokens, title):
    y = m = None
    for t in tokens:
        p = parse_period(t)
        if p:
            y, m = p[0], (p[1] if p[1] is not None else m)
    if y is None:
        mt = re.search(r"(20\d{2})년", title)
        y = int(mt.group(1)) if mt else None
    return y, m


def _blocks(sh):
    ws = sh.ws
    titles = []
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str):
                m = TITLE_RE.match(_s(c.value))
                if m:
                    titles.append((c.row, c.column, m.group(1), m.group(2).strip()))
    for r0, c0, region, what in titles:
        right = [c for r, c, *_ in titles if r == r0 and c > c0]
        c1 = min(right) - 1 if right else ws.max_column
        below = [r for r, c, *_ in titles if r > r0 and c0 <= c <= c1]
        r1 = min(below) - 1 if below else ws.max_row
        yield region, what, r0, c0, r1, c1


def _read_block(sh, region, what, r0, c0, r1, c1):
    # 자료 시작 행 = 제목 열에 'All' 이 처음 나오는 행
    start = next((r for r in range(r0 + 1, r1 + 1) if _s(sh.raw(r, c0)) == "All"), None)
    if start is None:
        return
    # 행 이름 열: 시작 행에 'All' 이 있고 바로 오른쪽이 값인 열 (월별 자료는 월마다 이름 열이 반복됨)
    label_cols = [c for c in range(c0, c1 + 1)
                  if _s(sh.raw(start, c)) == "All" and _s(sh.raw(start, c + 1)) != "All"]
    for vc in range(c0 + 1, c1 + 1):
        if vc in label_cols:
            continue
        lc = max(c for c in label_cols if c < vc)
        # 열 머리글: 값 열과 그 이름 열의 머리글 (병합을 펼쳐서)
        tokens = []
        for hr in range(r0 + 1, start):
            for cc in (lc, vc):
                t = _s(sh.val(hr, cc))
                if t and t not in tokens:
                    tokens.append(t)
        if not any(_s(sh.raw(r, vc)) for r in range(start, r1 + 1)):
            continue  # 빈 열
        year, month = _year_month(tokens, what)
        cats = [t for t in tokens if t not in SKIP_HEAD and not parse_period(t)]
        col = cats[-1] if cats else "N"  # 항목 머리글이 없으면(N·Sum 뿐) 'N'
        cls = ""
        for r in range(start, r1 + 1):
            label = _s(sh.raw(r, lc))
            if not label:
                continue
            nxt = next((_s(sh.raw(rr, lc)) for rr in range(r + 1, r1 + 1) if _s(sh.raw(rr, lc))), "")
            if label == "All":
                cls, item = "", "All"
            elif r + 1 <= r1 and sh.merged_from_above(r + 1, vc):
                cls = label  # 분류 이름 행: 값은 다음 행(첫 항목) 것
                continue
            elif not label[0].isdigit() and nxt[:1].isdigit() and not re.match(r"1(\s|$)", nxt):
                # 분류 이름 행인데 첫 항목 행이 아예 없음(SD_CD 다음이 바로 '2') → 이 행 값이 첫 항목 것
                cls, item = label, FIRST
            else:
                item = label
            v = sh.val(r, vc)
            if isinstance(v, str):
                v = _s(v)
                if v in ("", "."):
                    v = None  # 빈칸·'.'(SAS 결측) → 빈칸 / '*'(비식별)은 그대로
            yield dict(region=region, title=what, year=year, month=month,
                       rclass=cls, item=item, col=col, value=v, src=(sh.ws.title, sh.coord(r, vc)))


# 청년창업 자료: 제목에 연월이 들어가고 병합 없이 이름·값이 한 줄에 나란히 있음. 4칸이 한 달치 묶음
#     동구, 202507, 대표자 성별 '전체' 창업 사업체수
#               202507          202507
#     전체      29213   청년    6314        ← 왼쪽 이름·값 = 전체창업, 오른쪽 이름·값 = 청년창업
#     1         16911   1       3548        ← 성별 1·2·9 / 연령 '19~24세' / 개폐업 '1 신규' / 산업 'A'
# 한쪽만 있는 묶음(개폐업)은 머리글('전체'·'청년'), 머리글이 'All'이면 제목의 '전체'·'청년'으로 구분.
# 행 이름은 월별 사업체 현황 SDC 와 같게 맞춰 매핑표의 대응(남자↔1, 신규 사업체↔1 신규, 미상↔9)을 그대로 씀
CHANGUP_RE = re.compile(r"^(20\d{2})(\d{2}),\s*(.+?)\s*'(전체|청년)'\s*창업\s*사업체수$")
CHANGUP_KIND = [("개폐업", "청년창업_개·폐업별"), ("산업", "청년창업_산업분류별"), ("성별", "청년창업_성·연령별")]


def _read_changup(sh, region, what, r0, c0, r1, c1):
    year, month, topic, word = CHANGUP_RE.match(what).groups()
    kind = next((k for w, k in CHANGUP_KIND if w in topic), None)
    head = next((r for r in range(r0 + 1, r1 + 1) if _s(sh.raw(r, c0)) in ("All", "전체", "청년")), None)
    if kind is None or head is None:
        return
    pairs = [lc for lc in (c0, c0 + 2) if lc + 1 <= c1 and _s(sh.raw(head, lc))]
    for i, lc in enumerate(pairs):
        h = _s(sh.raw(head, lc))
        who = h if h in ("전체", "청년") else (("전체", "청년")[i] if len(pairs) == 2 else word)
        cls = ""
        for r in range(head, r1 + 1):
            label = _s(sh.raw(r, lc))
            if not label:
                continue
            if r != head and r + 1 <= r1 and sh.merged_from_above(r + 1, lc + 1):
                continue  # 분류 이름 행('대표자성별'·'연령대'): 값은 병합된 다음 행(첫 항목) 것
            if r == head:
                rclass, item = "", "All"
            elif kind == "청년창업_개·폐업별":
                cls = {"1 신규": "new", "1 폐업": "del"}.get(label, cls)  # '2 아님' 은 바로 위 분류
                rclass, item = cls, label
            elif kind == "청년창업_산업분류별":
                rclass, item = "산업대분류", label
            else:
                rclass, item = ("대표자성별" if label in ("1", "2", "9") else "대표자연령"), label
            v = sh.val(r, lc + 1)                    # 병합 칸이면 왼쪽 위 값
            if isinstance(v, str):
                v = _s(v) or None
            yield dict(region=region, title=kind, year=int(year), month=int(month),
                       rclass=rclass, item=item, col=f"{who}창업", value=v, src=(sh.ws.title, sh.coord(r, lc + 1)))


FIRST = "\x00첫 항목"   # 빠진 첫 항목 자리표시 → 같은 파일의 다른 블록에서 이름을 찾아 채움


def _code(item):
    m = re.match(r"\d+", item)
    return int(m.group(0)) if m else 10 ** 9


@lru_cache(maxsize=32)
def _read_cached(path, mtime):
    out = []
    wb = openpyxl.load_workbook(path, data_only=True)
    for ws in wb.worksheets:
        sh = _Sheet(ws)
        for region, what, *rest in _blocks(sh):
            read = _read_changup if CHANGUP_RE.match(what) else _read_block
            out.extend(read(sh, region, what, *rest))
    # 첫 항목 행이 빠진 블록: 같은 분류의 다른 블록에 있는 가장 작은 코드 항목 이름 ('1' · '1 29세 이하' …)
    known = {}
    for r in out:
        if r["item"] != FIRST and r["rclass"]:
            known.setdefault(r["rclass"], set()).add(r["item"])
    for r in out:
        if r["item"] == FIRST:
            r["item"] = min(known.get(r["rclass"], {"1"}), key=_code)
        r["src"] = (path,) + r["src"]          # 출처: (파일, 시트, 칸)
    return tuple(out)


def sdc_files(folder):
    """폴더 바로 아래 SDC 엑셀 (엑셀로 열어 둘 때 생기는 '~$' 임시 파일 제외)"""
    return sorted(p for p in Path(folder).glob("*.xlsx") if not p.name.startswith("~$"))


def read_sdc(*paths):
    """SDC 엑셀들 → 레코드 목록 (dict: region,title,year,month,rclass,item,col,value)"""
    recs = []
    for p in paths:
        p = Path(p)
        recs.extend(_read_cached(str(p), p.stat().st_mtime))
    return recs


if __name__ == "__main__":
    import sys, io, collections
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
    recs = read_sdc(*sys.argv[1:])
    print(len(recs), "values")
    for (reg, t), n in collections.Counter((r["region"], r["title"]) for r in recs).items():
        print(f"  {reg} | {t} | {n}")
