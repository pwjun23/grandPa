@echo off
title 엑셀 분류기 빌드 스크립트
echo 파이썬 환경을 확인하고 프로그램을 생성합니다...

:: 1. 필수 라이브러리 설치
python -m pip install openpyxl pyinstaller

:: 2. 실행파일 생성 (창 크기 조절 기능 포함됨)
:: --clean 옵션으로 찌꺼기 파일 제거
python -m PyInstaller --noconsole --onefile --clean main.py

echo.
echo ======================================================
echo   빌드가 완료되었습니다. [dist] 폴더를 확인하세요.
echo ======================================================
pause