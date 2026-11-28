@echo off
rem Lanceur du convertisseur PPTX -> image. Utilise le runtime Java embarque (rien a installer).
rem Variables optionnelles :
rem   PPTX2PICTURE_LOG        niveau de log : error, warn (defaut), info, debug
rem   PPTX2PICTURE_JAVA_OPTS  options JVM (defaut : -Xmx1g)
setlocal
set "HERE=%~dp0"
if "%PPTX2PICTURE_LOG%"=="" (set "LOGLEVEL=warn") else (set "LOGLEVEL=%PPTX2PICTURE_LOG%")
if "%PPTX2PICTURE_JAVA_OPTS%"=="" (set "JOPTS=-Xmx1g") else (set "JOPTS=%PPTX2PICTURE_JAVA_OPTS%")
"%HERE%runtime\bin\java.exe" %JOPTS% -Djava.awt.headless=true -Dorg.slf4j.simpleLogger.defaultLogLevel=%LOGLEVEL% -jar "%HERE%lib\pptx2picture.jar" %*
exit /b %ERRORLEVEL%
