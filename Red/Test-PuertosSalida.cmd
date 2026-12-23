@echo off
rem ============================================================================
rem  Test-PuertosSalida.cmd
rem
rem  Comprueba que puertos TCP permite la red hacia Internet. Hace la misma prueba que
rem  Test-PuertosSalida.ps1 sin usar PowerShell. Solo abre y cierra conexiones con
rem  curl.exe, incluido en Windows.
rem
rem  Uso:
rem    Test-PuertosSalida.cmd [/servidor nombre] [/puertos "22,443"]
rem                           [/carpeta "D:\Evidencias"] [/sinpausa]
rem
rem    /servidor   Servidor externo de prueba. Por defecto: portquiz.net, un servicio
rem                publico de terceros. Lo ideal es usar un servidor propio.
rem    /puertos    Puertos que se probaran, entre comillas y separados por comas.
rem    /carpeta    Donde guardar el resultado. Por defecto, la carpeta de este archivo.
rem                Debe estar fuera de cualquier repositorio de Git.
rem    /sinpausa   No espera una tecla al terminar.
rem
rem  Resultados:
rem    Permitido      Se establecio la conexion.
rem    Rechazado      Hubo un rechazo o no existe una ruta hacia el servidor.
rem    Sin respuesta  Se agoto el tiempo. Suele indicar un bloqueo.
rem  Rechazado y Sin respuesta no prueban por si solos un bloqueo: confirmelos con las
rem  reglas del firewall o desde otra red.
rem
rem  Version:    1.0.0
rem  Requisitos: Windows 10, Windows Server 2019 o posterior.
rem  Permisos:   Usuario estandar.
rem  ISO 27001:  Apoya la revision del control A.8.20 de ISO/IEC 27001:2022.
rem  Uso en clientes: ejecutar solo con autorizacion documentada. Si PowerShell esta
rem              bloqueado por politica, la autorizacion debe incluir el uso de este
rem              archivo. Si tambien esta bloqueado, detengase y pida una via autorizada.
rem              Un IDS o EDR puede detectar la prueba: avise antes al equipo de seguridad.
rem
rem  Este archivo no lleva tildes para que se lea bien en cualquier consola.
rem ============================================================================

setlocal EnableExtensions DisableDelayedExpansion
set "VERSION=1.0.0"
set "SIS=%SystemRoot%\System32"
set "CURL=%SystemRoot%\System32\curl.exe"
rem Se guardan ahora porque shift cambia el valor de %%0.
set "PROPIO=%~f0"
set "NOMBRE=%~nx0"
set "ORIGEN=%~dp0"
set "CARPETA="
set "PAUSA=Si"
set "FIN=0"
set "TMPDIR="
set "SERVIDOR=portquiz.net"
set "PUERTOS=21,22,23,25,53,80,110,143,443,445,1433,3306,3389,8080"

:argumentos
if "%~1"=="" goto :preparar
if "%~1"=="/?" goto :ayuda
if /i "%~1"=="/sinpausa" set "PAUSA=No" & shift & goto :argumentos
if "%~2"=="" goto :ayuda
if /i "%~1"=="/servidor" set "SERVIDOR=%~2" & shift & shift & goto :argumentos
if /i "%~1"=="/puertos" set "PUERTOS=%~2" & shift & shift & goto :argumentos
if /i "%~1"=="/carpeta" set "CARPETA=%~2" & shift & shift & goto :argumentos
goto :ayuda

:preparar
if not exist "%CURL%" goto :sin_curl
call :elegir_protocolo
if not defined PROTOCOLO goto :sin_protocolo
set "INVALIDO="
for %%P in (%PUERTOS%) do call :validar_puerto %%P
if defined INVALIDO echo ERROR: puerto no valido: %INVALIDO%
if defined INVALIDO set "FIN=1" & goto :salir

if not defined CARPETA set "CARPETA=%ORIGEN%"
if "%CARPETA:~-1%"=="\" set "CARPETA=%CARPETA:~0,-1%"
for %%I in ("%CARPETA%\.") do set "CARPETA=%%~fI"

rem Rechazar una carpeta que este dentro de un repositorio de Git.
set "REVISAR=%CARPETA%"
:revisar_git
if exist "%REVISAR%\.git" goto :en_git
for %%I in ("%REVISAR%\..") do set "SUPERIOR=%%~fI"
if /i "%SUPERIOR%"=="%REVISAR%" goto :crear
set "REVISAR=%SUPERIOR%"
goto :revisar_git

:crear
if not exist "%CARPETA%\" mkdir "%CARPETA%"
if not exist "%CARPETA%\" goto :sin_carpeta

rem El formato de la fecha depende del idioma de Windows; se quitan los separadores.
set "MARCA=%DATE%_%TIME%"
set "MARCA=%MARCA:/=-%"
set "MARCA=%MARCA::=%"
set "MARCA=%MARCA:.=%"
set "MARCA=%MARCA:,=%"
set "MARCA=%MARCA: =%"
set "SALIDA=%CARPETA%\PuertosSalida_%COMPUTERNAME%_%MARCA%.txt"

set "TMPDIR=%TEMP%\auditoria_%RANDOM%%RANDOM%"
mkdir "%TMPDIR%"
if not exist "%TMPDIR%\" goto :sin_temporal

set "PAGINA="
for /f "tokens=2 delims=:" %%C in ('%SIS%\chcp.com') do set "PAGINA=%%C"
set "PAGINA=%PAGINA: =%"
set "PAGINA=%PAGINA:.=%"
set "FORMATO=No disponible"
for /f "tokens=2,*" %%A in ('%SIS%\reg.exe query "HKCU\Control Panel\International" /v sShortDate 2^>nul') do set "FORMATO=%%B"

call :calcular_hash "%PROPIO%"

>"%SALIDA%" echo #### RESULTADO DE CMD
if errorlevel 1 goto :sin_carpeta
>>"%SALIDA%" echo Script: %NOMBRE%
>>"%SALIDA%" echo Version: %VERSION%
>>"%SALIDA%" echo SHA256 del script: %HASH%
>>"%SALIDA%" echo Equipo: %COMPUTERNAME%
>>"%SALIDA%" echo Usuario: %USERDOMAIN%\%USERNAME%
>>"%SALIDA%" echo Fecha de inicio: %DATE% %TIME%
>>"%SALIDA%" echo Formato de fecha: %FORMATO%
>>"%SALIDA%" echo Pagina de codigos: %PAGINA%
>>"%SALIDA%" echo Autorizado por: (completar)
>>"%SALIDA%" echo Servidor: %SERVIDOR%
>>"%SALIDA%" echo Puertos: %PUERTOS%
>>"%SALIDA%" echo Tiempo de espera (ms): 3000

set "SRV_21=FTP"
set "SRV_22=SSH"
set "SRV_23=Telnet"
set "SRV_25=SMTP"
set "SRV_53=DNS"
set "SRV_80=HTTP"
set "SRV_110=POP3"
set "SRV_143=IMAP"
set "SRV_443=HTTPS"
set "SRV_445=SMB"
set "SRV_1433=SQL Server"
set "SRV_3306=MySQL"
set "SRV_3389=RDP"
set "SRV_8080=HTTP alterno"

set "TOTAL=0"
set "PERMITIDOS=0"
set "RECHAZADOS=0"
set "SINRESPUESTA=0"
set "SINDNS="

echo Probando puertos hacia %SERVIDOR%. Puede tardar un minuto...
>>"%SALIDA%" echo #### TABLA: Puertos
>>"%SALIDA%" echo Fecha,Servidor,IPDestino,Puerto,Servicio,Resultado
for %%P in (%PUERTOS%) do if not defined SINDNS call :probar %%P
if defined SINDNS goto :sin_dns

if "%PERMITIDOS%"=="0" echo AVISO: ningun puerto respondio. Puede ser un bloqueo total o que %SERVIDOR% no este disponible. Repita con otro servidor.

>>"%SALIDA%" echo #### TABLA: Resumen
>>"%SALIDA%" echo Indicador,Valor
>>"%SALIDA%" echo Puertos probados,%TOTAL%
>>"%SALIDA%" echo Permitidos,%PERMITIDOS%
>>"%SALIDA%" echo Rechazados,%RECHAZADOS%
>>"%SALIDA%" echo Sin respuesta,%SINRESPUESTA%
echo.
echo Probados: %TOTAL%   Permitidos: %PERMITIDOS%   Rechazados: %RECHAZADOS%   Sin respuesta: %SINRESPUESTA%
>>"%SALIDA%" echo Fecha de fin: %DATE% %TIME%
>>"%SALIDA%" echo #### FIN
call :calcular_hash "%SALIDA%"
echo Archivo: "%SALIDA%"
echo SHA256:  %HASH%
echo.
echo Anote el SHA256 junto con quien autorizo la ejecucion.
echo Para pasarlo a Excel, en su equipo: .\Red\ConvertTo-ResultadoExcel.ps1
goto :salir

:probar
rem Con estos protocolos, curl espera el saludo del servidor y no envia datos.
set "PROTO=%PROTOCOLO%"
if "%PROTO%"=="imap" if "%1"=="143" set "PROTO=pop3"
"%CURL%" -q -s --connect-timeout 3 -m 4 --noproxy "*" -o nul -w "%%{time_connect}|%%{remote_ip}" "%PROTO%://%SERVIDOR%:%1" >"%TMPDIR%\r.txt" <nul 2>nul
set "CODIGO=%ERRORLEVEL%"
if "%CODIGO%"=="6" set "SINDNS=Si" & exit /b 0
set "TIEMPO=0"
set "IP="
for /f "usebackq tokens=1,2 delims=|" %%A in ("%TMPDIR%\r.txt") do (
    set "TIEMPO=%%A"
    set "IP=%%B"
)
set "TIEMPO=%TIEMPO:.=%"
set "TIEMPO=%TIEMPO:0=%"
set "ESTADO=Sin respuesta"
if "%CODIGO%"=="7" set "ESTADO=Rechazado"
if defined TIEMPO set "ESTADO=Permitido"
if "%CODIGO%"=="0" set "ESTADO=Permitido"
set /a TOTAL+=1 >nul
if "%ESTADO%"=="Permitido" set /a PERMITIDOS+=1 >nul
if "%ESTADO%"=="Rechazado" set /a RECHAZADOS+=1 >nul
if "%ESTADO%"=="Sin respuesta" set /a SINRESPUESTA+=1 >nul
set "SERVICIO=Otro"
if defined SRV_%1 call set "SERVICIO=%%SRV_%1%%"
echo   %1 %SERVICIO%: %ESTADO%
>>"%SALIDA%" echo %DATE% %TIME:~0,8%,%SERVIDOR%,%IP%,%1,%SERVICIO%,%ESTADO%
exit /b 0

rem Elige un protocolo con el que curl espere el saludo del servidor, sin enviar datos.
:elegir_protocolo
set "PROTOCOLO="
set "VERSIONCURL="
for /f "tokens=2" %%A in ('%CURL% -V') do if not defined VERSIONCURL set "VERSIONCURL=%%A"
"%CURL%" -V | "%SIS%\findstr.exe" "telnet" >nul
if not errorlevel 1 set "PROTOCOLO=telnet"
"%CURL%" -V | "%SIS%\findstr.exe" "imap" >nul
if not errorlevel 1 set "PROTOCOLO=imap"
exit /b 0

:sin_protocolo
echo ERROR: el curl.exe de este equipo no sirve para probar puertos. Esto es lo que informa:
"%CURL%" -V
set "FIN=1"
goto :salir

:validar_puerto
set "RESTO="
for /f "delims=0123456789" %%X in ("%~1") do set "RESTO=%%X"
if defined RESTO set "INVALIDO=%~1" & exit /b 0
set "RESTO=%~1"
if "%RESTO:~0,1%"=="0" set "INVALIDO=%~1" & exit /b 0
if %~1 GTR 65535 set "INVALIDO=%~1"
exit /b 0

:sin_dns
echo ERROR: no se pudo resolver %SERVIDOR%. No es posible concluir nada sobre los puertos.
del "%SALIDA%"
set "FIN=1"
goto :salir

:calcular_hash
set "HASH="
for /f "skip=1 delims=" %%H in ('%SIS%\certutil.exe -hashfile "%~1" SHA256 2^>nul') do if not defined HASH set "HASH=%%H"
if not defined HASH set "HASH=No disponible" & exit /b 0
set "HASH=%HASH: =%"
if "%HASH:~63,1%"=="" set "HASH=No disponible" & exit /b 0
if not "%HASH:~64,1%"=="" set "HASH=No disponible"
exit /b 0

:sin_curl
echo ERROR: no existe "%CURL%"
echo Viene con Windows 10 desde la version 1803, Windows 11 y Windows Server 2019.
echo Este equipo tiene:
ver
set "FIN=1"
goto :salir

:en_git
echo ERROR: la carpeta esta dentro de un repositorio de Git: "%REVISAR%"
echo Copie este archivo a otra carpeta, o agregue: /carpeta "D:\Evidencias"
set "FIN=1"
goto :salir

:sin_carpeta
echo ERROR: no se puede escribir en la carpeta "%CARPETA%"
echo Indique otra con: /carpeta "D:\Evidencias"
set "FIN=1"
goto :salir

:sin_temporal
echo ERROR: no se puede crear una carpeta temporal en "%TEMP%"
set "FIN=1"
goto :salir

:ayuda
echo Uso:
echo    Test-PuertosSalida.cmd [/servidor nombre] [/puertos "22,443"]
echo                           [/carpeta "D:\Evidencias"] [/sinpausa]
echo.
echo    /servidor   Servidor externo de prueba. Por defecto: portquiz.net, un servicio
echo                publico de terceros. Lo ideal es usar un servidor propio.
echo    /puertos    Puertos que se probaran, entre comillas y separados por comas.
echo    /carpeta    Donde guardar el resultado. Por defecto, la carpeta de este archivo.
echo                Debe estar fuera de cualquier repositorio de Git.
echo    /sinpausa   No espera una tecla al terminar.
set "FIN=1"

:salir
if defined TMPDIR if exist "%TMPDIR%\" rmdir /s /q "%TMPDIR%"
if "%PAUSA%"=="Si" pause
endlocal & exit /b %FIN%
