"""KOSIS 파일 -> 통계표 틀(시트) 자동 입력 (머리글을 읽어 위치를 찾는 방식)"""
import re, sys
import pandas as pd
from lxml import etree
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

NS = {"s": "urn:schemas-microsoft-com:office:spreadsheet"}

# ---------- 1) KOSIS(XML 스프레드시트) -> 표준 테이블(long) ----------
def read_kosis_xml(path):
    root = etree.fromstring(open(path, "rb").read(),
        parser=etree.XMLParser(recover=True, huge_tree=True, encoding="euc-kr"))
    ws = root.findall("s:Worksheet", NS)[0]
    rows = [[(c.find("s:Data", NS).text if c.find("s:Data", NS) is not None else None)
             for c in r.findall("s:Cell", NS)] for r in ws.findall(".//s:Row", NS)]
    df = pd.DataFrame(rows[2:], columns=rows[1])
    ids = list(df.columns[:5])
    long = df.melt(id_vars=ids, var_name="period", value_name="value")
    long.columns = ["region", "sex", "age", "item", "unit", "period", "value"]
    m = long["period"].str.extract(r"(\d{4})\.(\d{2})")
    long["year"], long["month"] = m[0].astype(int), m[1].astype(int)
    long["value"] = pd.to_numeric(long["value"], errors="coerce")
    return long

# ---------- 2) 라벨 정규화 ----------
def norm(s):
    s = re.sub(r"\[.*?\]", "", str(s))          # [명] 제거
    s = s.replace("(", "-").replace(")", "")      # 시도내이동(시군구내) -> 시도내이동-시군구내
    return re.sub(r"[\s~–\-]", "", s)

def norm_age(s):
    return re.sub(r"[\s~–\-]", "", str(s))

# ---------- 3) 틀의 머리글을 읽어 '지도' 만들기 ----------
def merged_value(ws, r, c):
    v = ws.cell(r, c).value
    if v is not None:
        return v
    coord = ws.cell(r, c).coordinate
    for rng in ws.merged_cells.ranges:
        if coord in rng:
            return ws.cell(rng.min_row, rng.min_col).value
    return None

def build_maps(ws, year_row, month_row, item_row, first_col, sex_col, age_col, first_row):
    col_map = {}   # (연, 월, 항목) -> 열번호
    for c in range(first_col, ws.max_column + 1):
        item = ws.cell(item_row, c).value
        if item is None:
            continue
        y = int(re.sub(r"\D", "", str(merged_value(ws, year_row, c))))
        m = int(re.sub(r"\D", "", str(merged_value(ws, month_row, c))))
        col_map[(y, m, str(item).strip())] = c
    row_map = {}   # (성별, 연령) -> 행번호
    for r in range(first_row, ws.max_row + 1):
        age = ws.cell(r, age_col).value
        if age is None:
            continue
        row_map[(str(merged_value(ws, r, sex_col)).strip(), str(age).strip())] = r
    return row_map, col_map

# ---------- 4) 교차 입력 ----------
def fill(ws, data, region, row_map, col_map, trace=None):
    """trace(list)를 주면 (결과 시트, 결과 칸, 값, 원자료 위치) 를 덧붙임 (자료에 src 열이 있을 때)"""
    d = data[data.region == region]
    has_src = "src" in d.columns
    idx = {(r.sex, norm_age(r.age), norm(r["item"]), r.year, r.month): r.value
           for _, r in d.iterrows()}
    srcs = ({(r.sex, norm_age(r.age), norm(r["item"]), r.year, r.month): r.src for _, r in d.iterrows()}
            if has_src and trace is not None else {})
    items_k = sorted({k[2] for k in idx})
    report = []
    filled = 0
    for (sex, age), r in row_map.items():
        for (y, m, item), c in col_map.items():
            ni = norm(item)
            # 항목 매칭: 정확 일치 -> 접두 일치(유일할 때만)
            cands = [ni] if ni in items_k else [k for k in items_k if k.startswith(ni)]
            key_sex = sex if sex in ("계", "남자", "여자") else sex
            status = None
            if len(cands) > 1:
                status = f"항목 모호: 후보 {len(cands)}개"
            elif len(cands) == 0:
                status = "KOSIS에 없는 항목"
            else:
                k = (key_sex, norm_age(age), cands[0], y, m)
                if k not in idx:
                    has_sex = any(x[0] == key_sex for x in idx)
                    has_age = any(x[1] == norm_age(age) for x in idx)
                    has_per = any(x[3] == y and x[4] == m for x in idx)
                    status = ("KOSIS에 없는 성별" if not has_sex else
                              "KOSIS에 없는 연령구간" if not has_age else
                              "KOSIS에 없는 기간" if not has_per else "값 없음")
                else:
                    v = idx[k]
                    if pd.isna(v):
                        status = "비식별/결측(-, X)"
                    else:
                        ws.cell(r, c).value = int(v) if float(v).is_integer() else float(v)
                        filled += 1
                        if trace is not None:
                            trace.append((ws.title, ws.cell(r, c).coordinate, ws.cell(r, c).value, srcs.get(k)))
            if status:
                report.append((ws.title, sex, age, f"{y}.{m:02d}", item, status))
    return filled, report

if __name__ == "__main__":
    kosis, tmpl, out, region = sys.argv[1:5]
    data = read_kosis_xml(kosis)
    wb = load_workbook(tmpl)
    ws = wb["3-3. 청년이동"]
    row_map, col_map = build_maps(ws, year_row=3, month_row=4, item_row=5,
                                  first_col=3, sex_col=1, age_col=2, first_row=6)
    filled, report = fill(ws, data, region, row_map, col_map)
    # 리포트 시트
    rp = pd.DataFrame(report, columns=["시트", "성별", "연령", "기간", "항목", "사유"])
    summary = rp.groupby("사유").size().reset_index(name="칸 수")
    for name in [n for n in wb.sheetnames if n != ws.title]:
        del wb[name]
    rs = wb.create_sheet("자동입력_리포트")
    rs.append([f"지역: {region} / 입력 완료 {filled}칸 / 미입력 {len(report)}칸 (아래 사유 참고)"])
    rs["A1"].font = Font(bold=True)
    rs.append([])
    rs.append(["사유", "칸 수"])
    for _, r in summary.iterrows():
        rs.append([r["사유"], int(r["칸 수"])])
    rs.append([])
    rs.append(["성별", "연령", "기간", "항목", "사유"])
    for _, r in rp.drop_duplicates(["성별", "연령", "사유"]).iterrows():
        pass
    # 미입력 상세는 (사유, 성별, 연령, 항목) 단위로 압축
    comp = (rp.groupby(["사유", "성별", "연령", "항목"]).agg(기간수=("기간", "count")).reset_index())
    rs.append(["사유", "성별", "연령", "항목", "해당 기간 수"])
    for _, r in comp.iterrows():
        rs.append([r["사유"], r["성별"], r["연령"], r["항목"], int(r["기간수"])])
    for col, w in zip("ABCDE", [28, 10, 20, 26, 12]):
        rs.column_dimensions[col].width = w
    wb.save(out)
    print("filled", filled, "unfilled", len(report))
    print(summary.to_string(index=False))
