"""내부망용 실행 파일: 신청서.xlsx 를 읽어 신청 건마다 통계표를 만들어 결과/ 폴더에 저장.
통계표만들기.bat 을 더블클릭하면 실행됨. 웹사이트(main.py)와 같은 report.py 를 그대로 사용."""
import io
import os
import re
import sys
import traceback
import zipfile
from datetime import datetime
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill
    import pandas, lxml  # noqa: F401  report.py 가 사용
except ImportError as e:
    print(f"[오류] 필요한 프로그램이 설치되어 있지 않습니다: {e.name}")
    print("사용법.txt 의 '처음 설치' 부분대로 설치파일 폴더에서 설치한 뒤 다시 실행하세요.")
    print(f"(사용 중인 파이썬: {sys.executable})")
    sys.exit(1)

BASE = Path(__file__).parent
FORM = BASE / "신청서.xlsx"
OUT = BASE / "결과"
HEAD = ["신청번호", "기관명", "패키지", "비고"]


def package_names():
    """패키지 목록은 data/통계표틀.xlsx 에서 읽음 (틀에 새 패키지를 넣으면 자동 인식)"""
    from report import packages
    return list(packages())


def make_form():
    """신청서 양식 만들기 (없을 때만)"""
    names = package_names()
    wb = Workbook(); ws = wb.active; ws.title = "신청서"
    ws.append(HEAD)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F4E78")
    ws.append(["예시001", "전주시", "사업체, 청년", "← 이 줄은 지우고 실제 신청 내역을 적으세요"])
    for col, w in zip("ABCD", (12, 28, 26, 50)):
        ws.column_dimensions[col].width = w
    g = wb.create_sheet("작성방법")
    for line in ["■ 한 줄에 신청 한 건씩 적습니다.",
                 "■ 신청번호: 구독 신청 사이트의 신청번호 (비워도 됨, 결과 파일 이름 앞에 붙음)",
                 "■ 기관명: 전주시 / 전라남도 나주시 / 전주, 군산 / 전북(전북 시군 전체) 처럼 적습니다.",
                 f"■ 패키지: {', '.join(names)} 중 하나 이상. 여러 개는 쉼표로 구분 (예: 사업체, 청년)",
                 "   (패키지 목록은 data/통계표틀.xlsx 에서 읽습니다. 틀에 새 패키지를 넣으면 자동으로 추가됩니다.)",
                 "■ 기관명이 자료와 맞지 않으면 그 시트는 빈칸이 되고, 결과 파일의 '시연안내' 시트에 표시됩니다.",
                 "   → data/매핑표.xlsx 의 '기관명' 시트에 별칭을 등록하면 다음부터 맞춰집니다."]:
        g.append([line])
    g.column_dimensions["A"].width = 100
    wb.save(FORM)


def read_form():
    """신청서 → [(줄번호, 신청번호, 기관명, 패키지 원문)]"""
    ws = load_workbook(FORM, data_only=True).worksheets[0]
    rows = []
    for i, row in enumerate(ws.iter_rows(min_row=2, max_col=3, values_only=True), start=2):
        code, org, pkg = (str(v).strip() if v is not None else "" for v in row)
        if org or pkg:
            rows.append((i, code, org, pkg))
    return rows


def parse_package(text):
    """'사업체, 청년' / '사업체·청년' → '사업체·청년' (웹사이트와 같은 순서·표기)"""
    names = package_names()
    words = [w.strip() for w in re.split(r"[,，/、·\s]+", text) if w.strip()]
    picked = set()
    for w in words:
        if w in names:
            picked.add(w)
        else:
            raise ValueError(f"알 수 없는 패키지 '{w}' (가능: {', '.join(names)})")
    if not picked:
        raise ValueError("패키지가 비어 있음")
    return "·".join(p for p in names if p in picked)


def match_notes(path):
    """만든 통계표의 '매칭내역' 시트 → [(파일, 행…)] (zip 이면 안의 파일마다)"""
    if str(path).endswith(".zip"):
        with zipfile.ZipFile(path) as z:
            books = [(n, io.BytesIO(z.read(n))) for n in z.namelist() if n.endswith(".xlsx")]
    else:
        books = [(Path(path).name, path)]
    out = []
    for name, f in books:
        wb = load_workbook(f, read_only=True)
        if "매칭내역" in wb.sheetnames:
            out += [(name,) + tuple(r) for r in wb["매칭내역"].iter_rows(min_row=2, values_only=True) if r[0]]
        wb.close()
    return out


def check_notes(path):
    """만든 통계표(xlsx 또는 zip 안의 xlsx)의 '시연안내' 시트에서 [확인 필요] 문구만 → [(파일, 문구)]"""
    if str(path).endswith(".zip"):
        with zipfile.ZipFile(path) as z:
            books = [(n, io.BytesIO(z.read(n))) for n in z.namelist() if n.endswith(".xlsx")]
    else:
        books = [(Path(path).name, path)]
    out = []
    for name, f in books:
        wb = load_workbook(f, read_only=True)
        if "시연안내" in wb.sheetnames:
            for (v,) in wb["시연안내"].iter_rows(min_col=1, max_col=1, values_only=True):
                if isinstance(v, str) and "[확인 필요]" in v:
                    out.append((name, v.replace("· [확인 필요] ", "").strip()))
        wb.close()
    return out


def group_key(text, org):
    """신청마다 다른 부분(기관명, 자료가 있는 시군구 목록, 칸 수)을 지워 같은 종류끼리 묶음"""
    t = re.sub(r"\s*\(자료가 있는 시군구:[^)]*\)", "", text)
    t = t.replace(f"'{org}'", "'(신청 기관)'")
    t = re.sub(r"입력한 \d+칸.*", "원자료 대조에서 불일치·출처 없음 발생", t)
    return re.sub(r"^(\d+(?:-\d+)*)\.\s*[^:]*:", lambda m: m.group(1) + ":", t)   # '1-1. 전주시 덕진구:' → '1-1:'


def save_checks(path, checks, matches=()):
    """점검결과 엑셀: 요약(같은 종류끼리 묶어 몇 건에서 나왔는지) + 전체(신청·파일별)"""
    wb = Workbook()
    ws = wb.active
    ws.title = "요약"
    ws.append(["확인 사항 (같은 종류끼리 묶음)", "나온 신청 수", "해당 신청"])
    groups = {}
    for label, org, fname, text in checks:
        groups.setdefault(group_key(text, org), []).append(label)
    for k, labels in sorted(groups.items(), key=lambda x: -len(set(x[1]))):
        ws.append([k, len(set(labels)), ", ".join(dict.fromkeys(labels))])
    ws2 = wb.create_sheet("전체")
    ws2.append(["신청", "파일", "확인 사항"])
    for label, org, fname, text in checks:
        ws2.append([label, fname, text])
    ws3 = wb.create_sheet("매칭내역")
    ws3.append(["신청", "결과 시트", "구분", "통계표 틀의 항목명", "↔ 원자료의 항목명", "연결 방법", "원자료 파일", "원자료 시트"])
    for label, fname, *row in matches:
        ws3.append([label] + list(row))
        if str(row[4]).startswith("연결 안 됨"):
            for c in ws3[ws3.max_row]:
                c.font = Font(color="C00000")
    ws3.auto_filter.ref = f"A1:H{max(ws3.max_row, 2)}"
    for col, width in zip("DEFGH", (40, 40, 28, 60, 16)):
        ws3.column_dimensions[col].width = width
    for w, widths in ((ws, (110, 12, 60)), (ws2, (30, 50, 120)), (ws3, (24, 34, 6))):
        for c in w[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F4E78")
        for col, width in zip("ABC", widths):
            w.column_dimensions[col].width = width
        w.freeze_panes = "A2"
    wb.save(path)
    return len(groups)


def safe(name):
    return re.sub(r'[\\/:*?"<>|\s,]+', "_", name).strip("_")


def main():
    print("=" * 60)
    print(" 지자체 데이터 구독 - 통계표 만들기")
    print("=" * 60)
    if not FORM.exists():
        make_form()
        print(f"\n신청서 양식을 새로 만들었습니다: {FORM.name}")
        print("신청 내역을 적고 저장한 뒤, 다시 더블클릭하세요.")
        return 0
    try:
        rows = read_form()
    except PermissionError:
        print("\n[오류] 신청서.xlsx 를 읽을 수 없습니다. 엑셀에서 열려 있으면 닫고 다시 실행하세요.")
        return 1
    rows = [r for r in rows if not r[1].startswith("예시")]
    if not rows:
        print("\n신청서.xlsx 에 적힌 신청이 없습니다. (예시 줄은 건너뜀)")
        return 0

    print("\n자료를 읽는 중입니다... (처음 한 번은 1~2분 걸릴 수 있습니다)")
    from report import make_report   # 자료 읽기가 오래 걸려 메시지 뒤에 불러옴

    OUT.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    log = [f"처리 시각: {datetime.now():%Y-%m-%d %H:%M}", ""]
    ok = fail = 0
    checks = []                                  # (신청, 기관명, 파일, 확인 사항)
    matches = []                                 # (신청, 파일, 매칭내역 행…)
    for n, (line, code, org, pkg) in enumerate(rows, 1):
        label = f"[{n}/{len(rows)}] {code + ' ' if code else ''}{org} / {pkg}"
        print(f"\n{label}")
        try:
            if not org:
                raise ValueError("기관명이 비어 있음")
            package = parse_package(pkg)
            name = "_".join(x for x in (safe(code), safe(org), package, "통계표") if x)
            how, path = make_report(package, org, str(OUT / f"{name}.xlsx"))
            print(f"   완료 → {Path(path).name}\n   {how}")
            log += [f"[성공] {line}행 {label}", f"       파일: {Path(path).name}", f"       {how}"]
            found = check_notes(path)
            short = f"{code + ' ' if code else ''}{org}"
            checks += [(short, org, fname, text) for fname, text in found]
            matches += [(short,) + m for m in match_notes(path)]
            log += [f"       [확인 필요] {text}" for _, text in found]
            if found:
                print(f"   확인 필요 {len(found)}건 (점검결과 엑셀 참고)")
            ok += 1
        except PermissionError:
            msg = "결과 파일이 엑셀에서 열려 있어 덮어쓸 수 없음 (닫고 다시 실행)"
            print(f"   [실패] {msg}"); log.append(f"[실패] {line}행 {label}: {msg}"); fail += 1
        except Exception as e:
            print(f"   [실패] {e}"); log.append(f"[실패] {line}행 {label}: {e}"); fail += 1
            log.append(traceback.format_exc())

    log_path = OUT / f"처리기록_{stamp}.txt"
    log_path.write_text("\n".join(log + ["", f"성공 {ok}건 · 실패 {fail}건"]), encoding="utf-8-sig")
    check_path = OUT / f"점검결과_{stamp}.xlsx"
    kinds = save_checks(check_path, checks, matches) if checks or matches else 0
    print("\n" + "=" * 60)
    print(f" 끝. 성공 {ok}건 · 실패 {fail}건   (기록: 결과\\{log_path.name})")
    if checks:
        print(f" 확인 필요 {len(checks)}건 · {kinds}종류 → 결과\\{check_path.name} 의 '요약' 시트를 먼저 보세요")
    else:
        print(" 확인 필요 사항 없음")
    print("=" * 60)
    if os.name == "nt":
        os.startfile(OUT)
    return 1 if fail else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:
        traceback.print_exc()
        print("\n[오류] 예상하지 못한 문제가 생겼습니다. 위 내용을 담당자에게 전달해 주세요.")
        sys.exit(1)
