@echo off
REM ============================================================
REM  Statik surumu YERELDE test eder (yuklemeden once denemek icin).
REM  Cift tiklayin; tarayicida http://127.0.0.1:8010 acilir.
REM  Not: index.html'i dogrudan cift tiklamak CALISMAZ; bu sunucu
REM  gereklidir cunku motor dosyalari fetch ile yuklenir.
REM ============================================================
cd /d "%~dp0"
echo Yerel test sunucusu baslatiliyor...  (kapatmak icin bu pencereyi kapatin)
start "" http://127.0.0.1:8010
python -m http.server 8010 --bind 127.0.0.1
pause
