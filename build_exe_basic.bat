@echo off
cd /d "%~dp0"

echo ============================================================
echo  네이버 지면뉴스 크롤러 exe 빌드 (기본 컴파일, PyInstaller)
echo  main.py -^> dist_basic\naver_news_crawler_basic.exe
echo ------------------------------------------------------------
echo  - 소요 시간: 1~3분 (빠른 대신 디컴파일 가능 = 소스 보호 안 됨)
echo  - 배포용은 build_exe.bat (Nuitka, 디컴파일 방지) 사용 권장
echo  - 주의: 기존 exe가 실행 중이면 실패합니다.
echo ============================================================
echo.

python -m PyInstaller ^
    --onefile ^
    --noconfirm ^
    --name naver_news_crawler_basic ^
    --distpath dist_basic ^
    --workpath build_basic ^
    --specpath build_basic ^
    main.py

echo.
if %errorlevel%==0 (
    echo [완료] dist_basic\naver_news_crawler_basic.exe 생성 완료
    echo 중간 빌드 폴더를 정리합니다...
    if exist "build_basic" rd /s /q "build_basic"
) else (
    echo [실패] 빌드 오류가 발생했습니다. exit code %errorlevel%
    echo   - exe가 실행 중이었다면 종료 후 다시 실행하세요.
)
echo.
pause
