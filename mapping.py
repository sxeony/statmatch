"""담당자가 고치는 대응표: data/매핑표.xlsx

시트 구성
  작성 가이드          처음 보는 사람용 안내 (읽기 전용)
  기관명              신청 기관명(별칭) → SDC 시군구 이름  예) 빛가람 혁신도시 → 나주시
  행 이름             틀 행 글자 → SDC 항목              예) 남자 → 1, 신규 사업체 → 1 신규
  구역                틀 A열 구역 → SDC 분류 이름         예) 성별 → SD_CD  (같은 구역을 여러 줄로)
  합계 열             SDC 'All' 열에 해당하는 틀 글자     예) 합계, 일반가구
  시장·상권 이름       SDC 이름 → 표에 쓸 이름             예) 정남진장흥토요시 → 정남진장흥토요시장
  참고_자료 시군구     data/자료·KOSIS 에 실제로 있는 시군구 이름 (자동 생성, 읽기 전용)

입력 시트는 1행 머리글, 2행부터 A·B열(노란 칸)에 한 줄씩. 저장하면 다음 승인(또는 재생성)부터 반영된다.
`python mapping.py` : 입력한 내용은 그대로 두고 가이드·서식·참고 시트를 새로 만든다.
"""
import re
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

PATH = Path(__file__).parent / "data" / "매핑표.xlsx"

DEFAULTS = {
    "기관명": [("전주 덕진구", "전주시 덕진구"), ("전주 완산구", "전주시 완산구")],
    "행 이름": [("합계", "All"), ("전체 사업체", "All"), ("남자", "1"), ("여자", "2"), ("그 외", "9"),
              ("신규 사업체", "1 신규"), ("폐업 사업체", "1 폐업"), ("미상", "9")],
    "구역": [("성별", "SD_CD"), ("성별", "대표자성별"), ("연령", "age"), ("연령", "대표자연령")],
    "합계 열": [("합계",), ("일반가구",)],
    "시장·상권 이름": [
        ("곡성기차마을전/th>", "곡성기차마을전통시장"),
        ("굴비골영광시장(구영/th>", "굴비골영광시장"),
        ("정남진장흥토요시", "정남진장흥토요시장"),
        ("대덕읍전통시장(대덕시", "대덕시장"),
        ("국민은행사거리(모현현대4차방면)정류/th>", "국민은행사거리(모현현대4차방면)정류장"),
        ("다시5일시장", "다시샛골전통시장"),
        ("옥과5일시장", "옥과전통시장"),
        ("창평전통시장", "창평시장"),
        ("익산 구시장", "구시장"),
        ("익산금마시장", "금마시장"),
    ],
}
# 시트별: (A열 머리글, B열 머리글, 언제 입력하나, 예시)
SHEET_INFO = {
    "기관명": ("신청 기관명 (별칭)", "SDC 시군구 이름",
             "결과의 '시연안내' 시트에 빨간 글씨로 '[확인 필요] 기관명 … 맞지 않아 빈칸'이 나올 때. "
             "신청서에 적힌 기관 이름을 프로그램이 어느 시군구인지 모를 때입니다.",
             "빛가람 혁신도시 → 나주시. 한 기관이 시군구 여러 곳이면 줄을 나눠 적습니다 "
             "(예: 전주시 → 전주시 덕진구 / 전주시 → 전주시 완산구). "
             "B열은 '참고_자료 시군구' 시트의 이름을 그대로 복사해 붙여 넣으세요."),
    "행 이름": ("통계표 틀의 행 이름", "SDC 자료의 항목",
              "통계표는 채워졌는데 특정 행만 계속 빈칸일 때. "
              "틀에는 '남자'라고 적혀 있는데 SDC 자료에는 '1'처럼 전혀 다른 글자(주로 코드값)로 되어 있을 때입니다.",
              "남자 → 1, 여자 → 2, 신규 사업체 → 1 신규. "
              "'30~39세'와 '2 30-39'처럼 앞 번호·'세'·띄어쓰기·-/~ 만 다른 것은 자동으로 맞추므로 적지 않아도 됩니다."),
    "구역": ("통계표 틀의 구역 (A열)", "SDC 분류 이름",
           "새로 받은 SDC 자료에서 성별·연령 같은 분류의 이름(열 이름)이 바뀌어 그 구역 전체가 빈칸일 때.",
           "성별 → SD_CD, 성별 → 대표자성별. 한 구역에 분류 이름이 여럿이면 줄을 나눠 적습니다. "
           "새 자료가 성별을 SEX_CD 로 적었다면 '성별 → SEX_CD' 한 줄을 추가합니다."),
    "합계 열": ("SDC 'All' 열에 해당하는 틀 글자", None,
             "통계표의 '전체 합계' 열만 빈칸일 때. 틀에 '합계'·'일반가구' 말고 다른 이름(예: 계, 전체)의 합계 열이 생겼을 때입니다.",
             "합계, 일반가구, 계 (A열에 한 줄씩. B열은 없음)"),
    "시장·상권 이름": ("SDC 자료의 이름", "표에 쓸 이름",
                  "결과 1-1(전통시장)·1-2(지역상권) 시트에서 이름이 잘려 보이거나(…/th>), "
                  "같은 시장이 연도마다 이름이 달라 두 줄로 나뉘어 나올 때.",
                  "정남진장흥토요시 → 정남진장흥토요시장, 옥과5일시장 → 옥과전통시장. "
                  "A열에는 결과에 보이는 이상한 이름을, B열에는 바르게 쓸 이름을 적습니다. 띄어쓰기는 무시하고 비교합니다."),
}
REF_SHEET = "참고_자료 시군구"
GUIDE_SHEET = "작성 가이드"

# 서식
BLUE, YELLOW, GRAY, RED = "1F3864", "FFF2CC", "F2F2F2", "C00000"
HEAD_FILL = PatternFill("solid", fgColor="DCE6F1")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
INPUT_ROWS = 60  # 입력 시트에서 노란 칸으로 칠해 둘 줄 수


# ───────────────────────── 작성 가이드 ─────────────────────────
# ("h1"|"h2"|"p"|"warn"|"table", 내용)  table 내용 = [머리글, 행, 행 …]
GUIDE = [
    ("h1", "매핑표 작성 가이드 – 처음 보는 분을 위한 설명"),
    ("p", "■ 이 파일은 무엇인가요?  통계표를 만드는 프로그램은 SDC 자료에 적힌 글자와 통계표 틀에 적힌 글자를 서로 비교해서, "
          "같은 칸을 찾아 숫자를 옮겨 적습니다. 그런데 뜻은 같은데 글자가 다른 경우가 있습니다. "
          "예를 들어 틀에는 '남자', SDC 자료에는 '1'로 적혀 있으면 프로그램은 둘이 같은 것인지 모릅니다. "
          "매핑표는 이럴 때 '이 글자는 저 글자와 같다'고 알려 주는 번역 사전입니다."),
    ("p", "■ 꼭 채워야 하나요?  아니요. 띄어쓰기, '세', 앞 번호, '-'와 '~' 같은 작은 차이는 프로그램이 알아서 맞춥니다. "
          "결과 엑셀에 빈칸이나 빨간 글씨 [확인 필요]가 생겼을 때만 해당 시트에 한 줄을 추가하면 됩니다. "
          "코드(프로그램)는 고칠 필요가 없습니다."),
    ("warn", "프로그램은 모르는 값을 절대 지어내지 않습니다. 짝을 못 찾은 칸은 빈칸으로 남기고, "
             "결과 엑셀의 '시연안내' 시트에 빨간 글씨 [확인 필요]로 이유를 적어 둡니다."),

    ("h2", "1. 한눈에 보기 – 시트별 역할"),
    ("table", [("시트", "한 줄 설명", "이럴 때 씁니다", "예시 (왼쪽 A열 → 오른쪽 B열)"),
               ("기관명", "신청한 기관 이름 → 자료의 시군구 이름", "기관명 매칭 실패로 시트 전체가 빈칸", "빛가람 혁신도시 → 나주시"),
               ("행 이름", "틀의 행 글자 → SDC 항목 글자", "특정 행만 계속 빈칸", "남자 → 1"),
               ("구역", "틀 A열의 묶음 이름 → SDC 분류 이름", "성별·연령 같은 구역 전체가 빈칸", "성별 → SD_CD"),
               ("합계 열", "'전체 합계'에 해당하는 틀의 열 이름", "합계 열만 빈칸", "계"),
               ("시장·상권 이름", "잘리거나 바뀐 시장·상권 이름 → 바른 이름", "이름이 잘림 / 같은 시장이 두 줄", "정남진장흥토요시 → 정남진장흥토요시장"),
               (REF_SHEET, "자료에 실제로 있는 시군구 이름 목록 (입력 안 함)", "기관명 시트 B열에 쓸 이름을 복사할 때", "나주시, 전주시 덕진구 …"),
               ]),

    ("h2", "2. 사용 순서"),
    ("table", [("순서", "할 일", "어디서"),
               ("①", "SDC 반출 자료(.xlsx)를 넣는다 (파일 이름은 자유)", "data\\ 폴더"),
               ("②", "통계표를 만든다", "웹: 담당자 화면에서 '승인' (이미 승인된 건은 '재생성')\n내부망: 통계표만들기.bat 더블클릭"),
               ("③", "결과 엑셀을 열어 '시연안내' 시트를 확인한다", "결과 엑셀 맨 뒤 시트 (내부망은 결과\\처리기록 txt 도)"),
               ("④", "빈칸·[확인 필요]가 있으면 이 매핑표의 알맞은 시트에 한 줄 추가 → 저장", "이 파일 (아래 6번 표에서 어느 시트인지 확인)"),
               ("⑤", "통계표를 다시 만든다 → 빈칸이 채워졌는지 확인", "②와 같은 곳"),
               ]),

    ("h2", "3. 따라 해 보기 – '빛가람 혁신도시'로 신청이 들어온 경우"),
    ("table", [("단계", "할 일", "화면에 보이는 것"),
               ("1. 문제 발견", "결과 엑셀의 '시연안내' 시트를 연다",
                "[확인 필요] 기관명 '빛가람 혁신도시'이(가) SDC 자료의 시군구와 맞지 않아 빈칸으로 둠"),
               ("2. 정확한 이름 찾기", f"매핑표의 '{REF_SHEET}' 시트에서 '나주시'를 찾아 복사한다", "나주시 | 전남광주통합특별시 | …"),
               ("3. 한 줄 적기", "'기관명' 시트의 빈 노란 줄에 적는다", "A열: 빛가람 혁신도시   B열: 나주시"),
               ("4. 저장", "매핑표를 저장한다 (Ctrl+S)", "-"),
               ("5. 다시 만들기", "웹은 '재생성', 내부망은 bat 다시 실행", "빈칸이 숫자로 채워지고 [확인 필요]가 사라짐"),
               ]),

    ("h2", "4. 시트별 작성법"),
    ("table", [("시트", "왼쪽(A열)에 적는 것", "오른쪽(B열)에 적는 것", "주의할 점"),
               ("기관명", "신청서에 적혀 오는 기관 이름 (별칭)", f"'{REF_SHEET}' 시트의 시군구 이름",
                "B열은 한 글자라도 다르면 못 찾음 → 꼭 복사해서 붙여 넣기. 시군구 여러 곳이면 같은 A열로 줄을 나눔"),
               ("행 이름", "통계표 틀에 보이는 행 글자 (예: 남자)", "SDC 자료의 항목 글자 (예: 1)",
                "1, 2, 9 같은 코드값은 SDC 자료와 똑같이. '30~39세' 같은 작은 차이는 적지 않아도 됨"),
               ("구역", "틀 맨 왼쪽(A열)의 묶음 이름 (예: 성별)", "SDC 자료에서 그 분류의 열 이름 (예: SD_CD)",
                "분류 이름이 여럿이면 줄을 나눔. 자료를 새로 받았는데 성별·연령 구역이 통째로 빈칸일 때 확인"),
               ("합계 열", "틀에서 '전체 합계'를 뜻하는 열 이름 (예: 계)", "(없음)",
                "SDC 자료의 'All'(전체) 값이 이 열에 들어감"),
               ("시장·상권 이름", "결과에 보이는 잘린·옛 이름", "바르게 쓸 이름 (가장 최근 공식 명칭)",
                "띄어쓰기는 무시. 같은 시장의 연도별 이름을 하나로 모을 때도 사용"),
               ]),

    ("h2", "5. 이름 통일 규칙"),
    ("table", [("구분", "이렇게 (O)", "이렇게 쓰지 않음 (X)", "설명"),
               ("시군구 이름 (SDC 제목)", "나주시 / 장수군 / 동구 / 전주시 덕진구", "나주 / 전라남도 나주시 / 전주덕진구",
                "행정구역 공식 명칭. 시·군·구 글자까지. 구가 있는 시는 '시 이름 + 한 칸 + 구 이름'"),
               ("SDC 블록 제목", "나주시, 2023년 거처종류별 1인가구\n나주시(3604), 거처종류별 가구", "2023 나주시 1인가구",
                "'시군구, 내용' 형식 (쉼표 필수, 괄호 안 코드는 있어도 됨)"),
               ("신청 기관명", "자유 (나주시, 나주, 전라남도 나주시, 광주 동구 모두 자동 인식)", "-",
                "자동 인식이 안 되는 별칭만 '기관명' 시트에 등록"),
               ("시장·상권 이름", "가장 최근 공식 명칭", "잘린 이름(…/th>), 연도마다 다른 이름",
                "'시장·상권 이름' 시트에서 하나로 통일"),
               ]),

    ("h2", "6. 결과가 이상할 때 – 증상별 해결"),
    ("table", [("증상 (결과 엑셀에서 보이는 것)", "원인", "조치"),
               ("[확인 필요] 기관명 … 맞지 않아 빈칸", "신청 기관명을 자료의 시군구와 연결 못 함", "'기관명' 시트에 '신청 기관명 → 시군구 이름' 추가"),
               ("자료 없음 → 빈칸", "그 통계표에 맞는 SDC 자료가 data\\ 에 없음", "해당 SDC 자료를 data\\ 에 넣기 (매핑표 아님)"),
               ("시트는 채워졌는데 특정 행만 빈칸", "틀 행 글자를 SDC 항목과 못 맞춤", "'행 이름' 시트에 '틀 글자 → SDC 항목' 추가"),
               ("성별·연령 같은 구역 전체가 빈칸", "SDC 자료의 분류 이름이 바뀜", "'구역' 시트에 '구역 → 새 분류 이름' 추가"),
               ("합계 열만 빈칸", "틀의 합계 열 이름을 모름", "'합계 열' 시트에 그 열 이름 추가"),
               ("특정 연도·월 열만 빈칸", "SDC 날짜 표기를 못 알아봄 / 그 기간 자료가 없음", "7번 표의 형식인지 확인"),
               ("시장 이름이 잘리거나 두 줄로 나뉨", "SDC 이름 잘림 / 연도마다 이름이 다름", "'시장·상권 이름' 시트에 추가"),
               ("숫자 대신 * 또는 .", "* = 비식별 처리(3·5 미만), . = 결측", "정상 (원자료 그대로, 고치지 않음)"),
               ]),

    ("h2", "7. 날짜(기간) 표기"),
    ("p", "SDC 자료의 열 머리글에 있는 기간은 아래 형식을 모두 알아봅니다. 한 파일 안에서는 한 가지 형식으로 통일하는 것을 권장합니다."),
    ("table", [("구분", "인식됨 (O)", "인식 안 됨 (X)"),
               ("연월", "202405 · 2024-05 · 2024.05 · 2024/05 · 2024.5 · 2024년 5월 · 엑셀 날짜 칸(2024-05-01)",
                "24.05 · 24년 5월 (연도 두 자리) · 5월 (연도 없음) · May-24"),
               ("연도", "2024 · 2024년 · 제목 안의 '2024년' (예: 나주시, 2024년 전통시장 현황)", "24년 · '24"),
               ]),
    ("p", "통계표 틀의 머리글은 지금처럼 '2025년'(위 칸) + '7월'(아래 칸)로 두면 됩니다. "
          "12월 다음 1월은 자동으로 다음 해로 계산합니다."),

    ("h2", "8. 입력 규칙"),
    ("table", [("규칙", "설명"),
               ("노란 칸에만 입력", "각 시트 A·B열의 노란 칸. 한 줄에 하나씩, 중간에 빈 줄이 있어도 괜찮음"),
               ("1행(머리글)·시트 이름은 바꾸지 않기", "프로그램이 시트 이름과 2행부터의 내용을 읽음"),
               ("오른쪽 안내 글은 지워도 무관", "프로그램은 A·B열만 읽음"),
               ("띄어쓰기는 신경 쓰지 않아도 됨", "비교할 때 띄어쓰기를 무시함"),
               ("코드값은 정확히", "행 이름 시트의 1, 2, 9 같은 코드는 SDC 자료와 똑같이"),
               ("저장하면 다음부터 반영", "다음에 통계표를 만들 때부터 적용. 이미 만든 파일은 다시 만들어야 바뀜"),
               ("줄을 지우면 원래대로", "등록한 줄을 지우면 그 보정만 빠짐. 잘못 적어도 그 줄 외에는 영향 없음"),
               ]),

    ("h2", "9. 자주 묻는 질문"),
    ("table", [("질문", "답"),
               ("매핑표를 잘못 고쳐서 결과가 더 이상해졌어요", "최근에 추가한 줄을 지우고 저장한 뒤 다시 만들면 원래대로 돌아갑니다."),
               ("매핑표 파일을 실수로 지웠어요", "통계표를 만들 때 기본 매핑표가 자동으로 새로 생깁니다. 직접 추가했던 줄은 다시 적어야 합니다."),
               ("시트를 새로 추가해도 되나요?", "아니요. 프로그램은 정해진 시트 이름만 읽습니다. 필요한 줄은 기존 시트에 추가하세요."),
               ("'참고_자료 시군구' 목록이 옛날 자료 기준이에요", "자료를 바꾼 뒤 담당 개발자가 'python mapping.py' 를 실행하면, 입력한 내용은 그대로 두고 목록만 새로 만듭니다."),
               ("어느 시트에 적어야 할지 모르겠어요", "6번 '증상별 해결' 표에서 결과 엑셀에 보이는 증상을 찾으면 시트가 나옵니다."),
               ]),
]


def _write_guide(ws):
    ws.sheet_view.showGridLines = False
    widths = {"A": 26, "B": 46, "C": 40, "D": 46}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    r = 1
    for kind, body in GUIDE:
        if kind == "h1":
            ws.cell(r, 1, body).font = Font(bold=True, size=16, color=BLUE)
            r += 2
        elif kind == "h2":
            r += 1
            ws.cell(r, 1, body).font = Font(bold=True, size=12, color=BLUE)
            r += 1
        elif kind in ("p", "warn"):
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
            c = ws.cell(r, 1, body)
            c.alignment = WRAP
            c.font = Font(bold=True, color=RED) if kind == "warn" else Font()
            ws.row_dimensions[r].height = 15 * (1 + len(body) // 95)
            r += 1
        elif kind == "table":
            head, *rows = body
            for j, h in enumerate(head, 1):
                c = ws.cell(r, j, h)
                c.font, c.fill, c.border, c.alignment = Font(bold=True), HEAD_FILL, BOX, WRAP
            r += 1
            for row in rows:
                lines = 1
                for j, v in enumerate(row, 1):
                    c = ws.cell(r, j, v)
                    c.border, c.alignment = BOX, WRAP
                    width = widths["ABCD"[j - 1]]
                    lines = max(lines, sum(1 + len(part) // max(1, int(width / 1.6)) for part in str(v).split("\n")))
                ws.row_dimensions[r].height = 15 * lines + 3
                r += 1


def _write_input(ws, name, rows):
    h1, h2, when, example = SHEET_INFO[name]
    heads = [h1] + ([h2] if h2 else [])
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill, c.border = Font(bold=True), HEAD_FILL, BOX
    ncol = len(heads)
    for i in range(2, max(INPUT_ROWS, len(rows) + 20) + 2):
        for j in range(1, ncol + 1):
            c = ws.cell(i, j)
            c.fill, c.border = PatternFill("solid", fgColor=YELLOW), BOX
    for i, row in enumerate(rows, 2):
        for j, v in enumerate(row[:ncol], 1):
            ws.cell(i, j, v)
    # 오른쪽 안내 (프로그램은 A·B열만 읽음)
    # 글이 긴 안내는 여러 줄을 병합해서 넣음 (입력 칸의 줄 높이는 그대로)
    note_col = ncol + 2
    blocks = [("이 시트는 언제 입력하나요?", when), ("예시", example),
              ("규칙", "노란 칸(A·B열)에만 한 줄씩 입력 · 1행과 시트 이름은 바꾸지 않기 · 저장하면 다음 승인부터 반영")]
    r = 1
    for title, body in blocks:
        ws.cell(r, note_col, title).font = Font(bold=True, color=BLUE)
        ws.merge_cells(start_row=r + 1, start_column=note_col, end_row=r + 3, end_column=note_col)
        ws.cell(r + 1, note_col, body).alignment = WRAP
        r += 5
    for j, w in enumerate([42] * ncol + [3, 70], 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    ws.freeze_panes = "A2"


def _write_reference(ws):
    """data/자료 SDC 와 KOSIS 파일에 실제로 있는 시군구 이름 목록"""
    from sdc import read_sdc
    from sanggwon import sido_of
    import kosis
    data = PATH.parent
    found = {}
    files = kosis.sdc_inputs(data)
    for r in (read_sdc(*files) if files else []):
        found.setdefault(r["region"], set()).add(re.sub(r"20\d{2}년\s*", "", r["title"]).strip())
    for key, by in kosis.employment(data).items():
        for reg in by:
            found.setdefault(reg, set()).add(f"KOSIS 고용 {key}")
    mig = kosis.youth_migration(data)
    for reg in ([] if mig is None else mig.region.unique()):
        found.setdefault(reg, set()).add("KOSIS 청년이동")
    for reg in kosis.idong(data):
        found.setdefault(reg, set()).add("인구이동")
    heads = ("시군구 이름 (이대로 복사)", "시도", "자료 종류 수", "있는 자료")
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill, c.border = Font(bold=True), HEAD_FILL, BOX
    for i, (reg, kinds) in enumerate(sorted(found.items(), key=lambda x: (sido_of(x[0]), x[0])), 2):
        for j, v in enumerate((reg, sido_of(reg), len(kinds), ", ".join(sorted(kinds))), 1):
            c = ws.cell(i, j, v)
            c.border = BOX
            c.fill = PatternFill("solid", fgColor=GRAY)
    for col, w in zip("ABCD", (26, 22, 12, 120)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    note = ws.cell(1, 6, "자동 생성 · 입력하지 마세요. 자료를 바꾼 뒤 'python mapping.py' 를 실행하면 새로 만들어집니다.")
    note.font = Font(italic=True, color="666666")


def _read_inputs(path):
    """기존 매핑표의 입력 내용 (없으면 기본값)"""
    if not Path(path).exists():
        return {n: list(v) for n, v in DEFAULTS.items()}
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {}
    for name in DEFAULTS:
        if name not in wb.sheetnames:
            out[name] = list(DEFAULTS[name])
            continue
        ncol = 2 if SHEET_INFO[name][1] else 1
        rows = []
        for row in wb[name].iter_rows(min_row=2, max_col=ncol, values_only=True):
            vals = tuple(" ".join(str(v).split()) if v is not None else "" for v in row)
            if vals and vals[0]:
                rows.append(vals)
        out[name] = rows
    return out


def rebuild(path=PATH):
    """입력한 내용은 그대로 두고 가이드·서식·참고 시트를 새로 만듦"""
    inputs = _read_inputs(path)
    wb = openpyxl.Workbook()
    _write_guide(wb.active)
    wb.active.title = GUIDE_SHEET
    for name in DEFAULTS:
        _write_input(wb.create_sheet(name), name, inputs[name])
    try:
        _write_reference(wb.create_sheet(REF_SHEET))
    except Exception as e:  # 자료를 못 읽어도 매핑표는 만들어야 함
        wb[REF_SHEET]["A1"] = f"자료 목록을 만들지 못했습니다: {e}"
    wb.save(path)
    return inputs


create_default = rebuild  # 파일이 없을 때


_cache = {"mtime": None, "data": None}


def load(path=PATH):
    """매핑표 → dict(org_alias, row_alias, section, total_cols, name_alias). 파일이 바뀌었을 때만 다시 읽음"""
    path = Path(path)
    if not path.exists():
        rebuild(path)
    mtime = path.stat().st_mtime
    if _cache["mtime"] == mtime:
        return _cache["data"]

    rows = _read_inputs(path)
    section, org_alias = {}, {}
    for k, v in rows["구역"]:
        if v:
            section.setdefault(k, set()).add(v)
    for k, v in rows["기관명"]:
        if v:
            org_alias.setdefault(re.sub(r"\s+", "", k), []).append(v)
    data = dict(
        org_alias=org_alias,
        row_alias={k: v for k, v in rows["행 이름"] if v},
        section=section,
        total_cols={r[0] for r in rows["합계 열"]},
        name_alias={re.sub(r"\s+", "", k): v for k, v in rows["시장·상권 이름"] if v},
    )
    _cache.update(mtime=mtime, data=data)
    return data


if __name__ == "__main__":
    import sys, io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
    kept = rebuild()
    print("만듦:", PATH)
    for n, rows in kept.items():
        print(f"  {n}: {len(rows)}줄 유지")
