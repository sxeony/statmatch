"""내부망에 가져갈 폴더(내부망용/) 만들기 — 웹사이트 파일은 빼고 통계표 생성에 필요한 것만 복사.
  python 내부망용_만들기.py                 → 내부망용/ 폴더 생성
  python 내부망용_만들기.py --wheels 3.9    → + 내부망 PC 파이썬 3.9용 설치파일(인터넷 필요)도 받아 넣음"""
import argparse
import shutil
import subprocess
import sys
from pathlib import Path

BASE = Path(__file__).parent
DEST = BASE / "내부망용"
CODE = ["make_tables.py", "report.py", "mapping.py", "fill_template.py", "sanggwon.py", "kosis.py", "sdc.py", "sdc_fill.py"]
EXTRA = ["통계표만들기.bat", "사용법.txt"]
LIBS = ["openpyxl>=3.1", "pandas>=2.0", "lxml>=5.0"]
SKIP_DATA = {"전북", "전남"}          # 정답 비교용(verify_answers.py) — 내부망 운영에는 필요 없음

INSTALL_BAT = r'''@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 설치파일 폴더에서 openpyxl, pandas, lxml 을 설치합니다 (인터넷 필요 없음)
where python >nul 2>nul && (
    python -m pip install --no-index --find-links 설치파일 -r requirements.txt
    goto end
)
py -3 -m pip install --no-index --find-links 설치파일 -r requirements.txt
:end
echo.
pause
'''


def ignore_data(folder, names):
    top = Path(folder) == BASE / "data"
    return [n for n in names if n.startswith("~$") or n == ".gitkeep" or (top and n in SKIP_DATA)]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--wheels", metavar="파이썬버전", help="내부망 PC 파이썬 버전 (예: 3.9, 3.11)")
    args = ap.parse_args()

    if DEST.exists():
        shutil.rmtree(DEST)
    DEST.mkdir()
    for name in CODE + EXTRA:
        shutil.copy2(BASE / name, DEST / name)
    shutil.copytree(BASE / "data", DEST / "data", ignore=ignore_data)
    (DEST / "requirements.txt").write_text("\n".join(LIBS) + "\n", encoding="utf-8")
    (DEST / "결과").mkdir()

    sys.path.insert(0, str(BASE))
    import make_tables
    make_tables.FORM = DEST / "신청서.xlsx"
    make_tables.make_form()

    if args.wheels:
        print(f"파이썬 {args.wheels}용 설치파일 받는 중...")
        subprocess.run([sys.executable, "-m", "pip", "download", *LIBS, "-d", str(DEST / "설치파일"),
                        "--only-binary=:all:", "--platform", "win_amd64",
                        "--python-version", args.wheels], check=True)
        with open(DEST / "설치.bat", "w", encoding="utf-8", newline="\r\n") as f:
            f.write(INSTALL_BAT)

    print(f"완료: {DEST}")
    print("이 폴더를 통째로 반입하면 됩니다. (사용법.txt 참고)")


if __name__ == "__main__":
    main()
