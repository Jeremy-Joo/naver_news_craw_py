@echo off
cd /d "%~dp0"

echo ============================================================
echo  네이버 지면뉴스 크롤러 exe 빌드 (Nuitka, 디컴파일 방지)
echo  main.py -^> dist_nuitka\naver_news_crawler_nuitka.exe
echo ------------------------------------------------------------
echo  - 소요 시간: 10~30분 (진행률 바가 단계별로 표시됩니다)
echo  - 주의: 기존 exe가 실행 중이면 마지막 단계에서 실패합니다.
echo  - 주의: 빌드는 한 번에 하나만 실행하세요. (동시 실행 시 충돌)
echo ============================================================
echo.

python -m nuitka ^
    --onefile ^
    --assume-yes-for-downloads ^
    --enable-plugin=tk-inter ^
    --windows-console-mode=attach ^
    --output-dir=dist_nuitka ^
    --output-filename=naver_news_crawler_nuitka.exe ^
    main.py

echo.
if %errorlevel%==0 (
    echo [완료] dist_nuitka\naver_news_crawler_nuitka.exe 생성 완료
    echo 중간 빌드 폴더를 정리합니다...
    if exist "dist_nuitka\main.build" rd /s /q "dist_nuitka\main.build"
    if exist "dist_nuitka\main.dist" rd /s /q "dist_nuitka\main.dist"
    if exist "dist_nuitka\main.onefile-build" rd /s /q "dist_nuitka\main.onefile-build"
) else (
    echo [실패] 빌드 오류가 발생했습니다. exit code %errorlevel%
    echo   - exe가 실행 중이었다면 종료 후 다시 실행하세요.
    echo   - 다른 빌드가 동시에 돌고 있었다면 하나만 실행하세요.
)
echo.
pause
