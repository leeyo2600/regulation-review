@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Vercel에 올립니다. 처음에는 브라우저가 열리면 Vercel 계정으로 로그인하세요.
echo 질문이 나오면 Enter(기본값)로 넘어가면 됩니다.
echo.
call npx --yes vercel@latest --prod
echo.
echo 위에 나온 https://...vercel.app 주소가 접속 주소입니다.
pause
