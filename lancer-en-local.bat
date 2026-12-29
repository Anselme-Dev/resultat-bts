@echo off
rem Lance le site sur cet ordinateur, avec le PHP de WAMP ou XAMPP.
cd /d "%~dp0"
set "PHP="
for /d %%d in (C:\wamp64\bin\php\php8*) do if exist "%%d\php.exe" set "PHP=%%d\php.exe"
if not defined PHP if exist C:\xampp\php\php.exe set "PHP=C:\xampp\php\php.exe"
if not defined PHP (
  echo PHP introuvable : installez WAMP ou XAMPP.
  pause
  exit /b 1
)
echo Site ouvert sur http://localhost:8099 - fermez cette fenetre pour arreter.
if not "%1"=="test" start "" http://localhost:8099
"%PHP%" -n -S localhost:8099 -t public
