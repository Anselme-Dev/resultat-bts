@echo off
rem Lance le site sur cet ordinateur, avec le PHP de WAMP ou XAMPP.
cd /d "%~dp0"
set "PHP="
for /d %%d in (C:\wamp64\bin\php\php8*) do if exist "%%d\php.exe" set "PHP=%%d\php.exe"
if not defined PHP if exist C:\xampp\php\php.exe set "PHP=C:\xampp\php\php.exe"
if not defined PHP echo PHP introuvable : installez WAMP ou XAMPP.& pause & exit /b 1
echo.
echo   Site : http://127.0.0.1:8099
echo   LAISSEZ CETTE FENETRE OUVERTE pendant l'utilisation.
echo.
if not "%1"=="test" start "" /min cmd /c "ping -n 3 127.0.0.1 >nul & start http://127.0.0.1:8099"
"%PHP%" -n -S 127.0.0.1:8099 -t public
echo Le serveur s'est arrete.
if not "%1"=="test" pause
