@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 통계표 만들기

rem 1) 폴더 안에 같이 넣어 둔 파이썬(python\python.exe)이 있으면 그것을 사용
if exist "python\python.exe" (
    "python\python.exe" make_tables.py
    goto end
)
rem 2) PC에 설치된 파이썬 사용
where python >nul 2>nul && (
    python make_tables.py
    goto end
)
where py >nul 2>nul && (
    py -3 make_tables.py
    goto end
)
echo.
echo [오류] 파이썬을 찾을 수 없습니다. 사용법.txt 의 "처음 설치" 부분을 확인하세요.

:end
echo.
pause
