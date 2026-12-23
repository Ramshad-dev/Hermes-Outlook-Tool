@echo off
setlocal EnableExtensions DisableDelayedExpansion

set "INTERACTIVE=0"
set "SCRIPT_DIR=%~dp0"
set "REPO_ROOT=%SCRIPT_DIR%.."
for %%I in ("%REPO_ROOT%") do set "REPO_ROOT=%%~fI"
set "PLUGIN_NAME=outlook"
set "PLUGINS_DIR="
set "PLUGIN_LINK="

set "ACTION=%~1"
if /I "%ACTION%"=="" goto :menu
if /I "%ACTION%"=="install" goto :install
if /I "%ACTION%"=="uninstall" goto :uninstall
if /I "%ACTION%"=="status" goto :status
if /I "%ACTION%"=="help" goto :usage
if /I "%ACTION%"=="-h" goto :usage
if /I "%ACTION%"=="--help" goto :usage
if /I "%ACTION%"=="/?" goto :usage
echo Unknown action: %ACTION%
echo.
goto :usage

:menu
set "INTERACTIVE=1"
cls
echo ============================================================
echo   Hermes Outlook Tool installer
echo ============================================================
echo   Repository: %REPO_ROOT%
echo.
echo   1. Install or reinstall the plugin
echo   2. Uninstall the plugin
echo   3. Show status
echo   4. Quit
echo.
set "CHOICE="
set /p "CHOICE=Select [1-4]: "
if "%CHOICE%"=="1" goto :install
if "%CHOICE%"=="2" goto :uninstall
if "%CHOICE%"=="3" goto :status
if "%CHOICE%"=="4" goto :quit
echo Invalid choice.
pause >nul
goto :menu

:find_hermes
set "PLUGINS_DIR="
set "PLUGIN_LINK="

where hermes >nul 2>nul
if errorlevel 1 (
  echo [error] 'hermes' is not on PATH.
  echo         Install Hermes Agent first or open a shell where 'hermes' works.
  exit /b 1
)

rem Do not capture 'hermes config path' output: Hermes blocks when that
rem subcommand writes to a pipe. Locate the config file on disk instead.
if defined HERMES_HOME if exist "%HERMES_HOME%\config.yaml" goto :hermes_found

set "HERMES_HOME="
if defined LOCALAPPDATA call :check_hermes_home "%LOCALAPPDATA%\hermes"
if defined HERMES_HOME goto :hermes_found
if defined APPDATA call :check_hermes_home "%APPDATA%\hermes"
if defined HERMES_HOME goto :hermes_found
if defined USERPROFILE call :check_hermes_home "%USERPROFILE%\.hermes"
if defined HERMES_HOME goto :hermes_found
if defined USERPROFILE call :check_hermes_home "%USERPROFILE%\hermes"
if defined HERMES_HOME goto :hermes_found

if defined LOCALAPPDATA set "HERMES_HOME=%LOCALAPPDATA%\hermes"
if not defined HERMES_HOME (
  echo [error] Could not determine the Hermes home directory.
  echo         Run 'hermes config path' and set HERMES_HOME manually.
  exit /b 1
)
if not exist "%HERMES_HOME%\config.yaml" (
  echo [warn] config.yaml was not found in %HERMES_HOME%.
  echo        Set HERMES_HOME to the correct directory if this is wrong.
)

:hermes_found
set "PLUGINS_DIR=%HERMES_HOME%\plugins"
set "PLUGIN_LINK=%PLUGINS_DIR%\%PLUGIN_NAME%"
exit /b 0

:check_hermes_home
if "%~1"=="" exit /b 1
if not exist "%~1\config.yaml" exit /b 1
set "HERMES_HOME=%~1"
exit /b 0

:is_junction
fsutil reparsepoint query "%~1" >nul 2>nul
if errorlevel 1 exit /b 1
exit /b 0

:banner
echo.
echo ============================================================
echo   Hermes Outlook Tool - %~1
echo ============================================================
echo.
exit /b 0

:install
if "%INTERACTIVE%"=="1" cls
call :banner "Install / reinstall"
call :find_hermes
if errorlevel 1 goto :fail

if not exist "%REPO_ROOT%\plugin.yaml" (
  echo [error] plugin.yaml was not found in:
  echo         %REPO_ROOT%
  goto :fail
)

echo [1/5] Preparing the Hermes plugins directory
if not exist "%PLUGINS_DIR%" mkdir "%PLUGINS_DIR%" >nul 2>nul
if not exist "%PLUGINS_DIR%" (
  echo [error] Could not create %PLUGINS_DIR%
  goto :fail
)

if exist "%PLUGIN_LINK%" (
  call :is_junction "%PLUGIN_LINK%"
  if errorlevel 1 (
    echo [error] %PLUGIN_LINK% already exists and is not a junction.
    echo         Move or remove it manually, then run install again.
    goto :fail
  )
  echo [2/5] Removing the existing plugin junction
  rmdir "%PLUGIN_LINK%"
  if exist "%PLUGIN_LINK%" (
    echo [error] Could not remove %PLUGIN_LINK%
    goto :fail
  )
) else (
  echo [2/5] No existing plugin junction
)

echo [3/5] Linking the checkout into Hermes
mklink /J "%PLUGIN_LINK%" "%REPO_ROOT%" >nul
if errorlevel 1 (
  echo [error] Could not create the directory junction.
  echo         Directory junctions require the target on a local volume.
  goto :fail
)
echo       %PLUGIN_LINK% -^> %REPO_ROOT%

echo [4/5] Validating the plugin and installing dependencies
pushd "%REPO_ROOT%" >nul
call hermes plugins doctor . --ci
if errorlevel 1 (
  popd
  echo [error] 'hermes plugins doctor' failed. Fix the reported errors and retry.
  goto :fail
)
call hermes plugins validate . --install-deps
if errorlevel 1 (
  popd
  echo [error] 'hermes plugins validate' failed. Fix the reported errors and retry.
  goto :fail
)
popd

echo [5/5] Enabling the plugin
call hermes plugins enable outlook --no-allow-tool-override
if errorlevel 1 (
  echo [error] 'hermes plugins enable outlook' failed.
  echo         Try running 'hermes plugins list' once, then retry.
  goto :fail
)

echo.
echo [ok] Hermes Outlook Tool installed.
echo.
echo Next steps:
echo   hermes outlook config
echo   hermes outlook status
echo   hermes outlook login
echo   hermes outlook test
echo.
echo Credentials file:
echo   run 'hermes config env-path' to find it
echo   default: %HERMES_HOME%\.env
goto :success

:uninstall
if "%INTERACTIVE%"=="1" cls
call :banner "Uninstall"
call :find_hermes
if errorlevel 1 goto :fail

set "PURGE=0"
if /I "%~2"=="--purge" set "PURGE=1"

echo [1/4] Checking the plugin junction
if exist "%PLUGIN_LINK%" (
  call :is_junction "%PLUGIN_LINK%"
  if errorlevel 1 (
    echo [error] %PLUGIN_LINK% is not a junction.
    echo         Refusing to delete a real directory. Remove it manually.
    goto :fail
  )
  echo       Junction is safe to remove.
) else (
  echo       No plugin junction found.
)

echo [2/4] Disabling the plugin
call hermes plugins disable outlook >nul 2>nul
if errorlevel 1 (
  echo       Plugin was not enabled, or Hermes could not disable it.
) else (
  echo       Disabled.
)

echo [3/4] Removing the plugin junction
if exist "%PLUGIN_LINK%" (
  rmdir "%PLUGIN_LINK%"
  if exist "%PLUGIN_LINK%" (
    echo [error] Could not remove %PLUGIN_LINK%
    goto :fail
  )
  echo       Removed %PLUGIN_LINK% - repository left untouched.
) else (
  echo       Nothing to remove.
)

if "%PURGE%"=="1" (
  echo [4/4] Purging cached token and new-email state
  if exist "%HERMES_HOME%\outlook" (
    rmdir /s /q "%HERMES_HOME%\outlook"
    echo       Removed %HERMES_HOME%\outlook
  ) else (
    echo       Nothing to purge.
  )
) else (
  echo [4/4] Keeping cached token and new-email state
  echo       Run '%~nx0 uninstall --purge' to delete %HERMES_HOME%\outlook
)

echo.
echo [ok] Hermes Outlook Tool uninstalled.
echo      The repository and the Hermes .env file were not modified.
goto :success

:status
if "%INTERACTIVE%"=="1" cls
call :banner "Status"
call :find_hermes
if errorlevel 1 goto :fail

echo Repository  : %REPO_ROOT%
echo Hermes home : %HERMES_HOME%
echo Plugins dir : %PLUGINS_DIR%
if exist "%PLUGIN_LINK%" (
  call :is_junction "%PLUGIN_LINK%"
  if errorlevel 1 (
    echo Plugin link : present, but not a junction
  ) else (
    echo Plugin link : junction present
  )
) else (
  echo Plugin link : missing
)
if exist "%HERMES_HOME%\outlook\token_cache.bin" (
  echo Token cache : present
) else (
  echo Token cache : not created yet
)
if exist "%HERMES_HOME%\outlook\state.db" (
  echo State DB    : present
) else (
  echo State DB    : not created yet
)
echo.
echo Enabled state: run 'hermes plugins show outlook'
echo Next check   : hermes outlook status
goto :success

:success
if "%INTERACTIVE%"=="1" (
  echo.
  pause >nul
  goto :menu
)
endlocal
exit /b 0

:fail
echo.
echo [failed] The operation did not complete.
if "%INTERACTIVE%"=="1" (
  pause >nul
  goto :menu
)
endlocal
exit /b 1

:usage
echo Usage: %~nx0 [install ^| uninstall [--purge] ^| status]
echo.
echo   install              Link this checkout into Hermes and enable the plugin.
echo   uninstall            Disable the plugin and remove the junction.
echo   uninstall --purge    Also delete the token cache and new-email state.
echo   status               Show detected paths and link state.
echo.
echo Run without arguments for an interactive menu.
endlocal
exit /b 0

:quit
endlocal
exit /b 0
