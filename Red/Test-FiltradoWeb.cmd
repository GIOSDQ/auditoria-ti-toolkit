@echo off
rem ============================================================================
rem  Test-FiltradoWeb.cmd
rem
rem  Comprueba si el filtrado web bloquea categorias de sitios no permitidas. Hace la
rem  misma prueba que Test-FiltradoWeb.ps1 sin usar PowerShell. Solicita la pagina
rem  principal de cada sitio con curl.exe, incluido en Windows.
rem
rem  Uso:
rem    Test-FiltradoWeb.cmd [/texto "Web Page Blocked"] [/lista sitios.csv]
rem                         [/carpeta "D:\Evidencias"] [/sinpausa]
rem
rem    /texto      Texto que aparece en la pagina de bloqueo del filtro del cliente. Sin
rem                este dato, una pagina de bloqueo puede confundirse con un sitio
rem                accesible.
rem    /lista      Archivo CSV con las columnas Dominio,Categoria,Control (Si o No).
rem    /carpeta    Donde guardar el resultado. Por defecto, la carpeta de este archivo.
rem                Debe estar fuera de cualquier repositorio de Git.
rem    /sinpausa   No espera una tecla al terminar.
rem
rem  Resultados:
rem    Accesible      El sitio respondio.
rem    Bloqueado      Hay evidencia del filtro: su pagina de bloqueo o un DNS anulado.
rem    Por verificar  Fallo por otra causa. No se cuenta como bloqueo sin evidencia.
rem
rem  Usa el proxy configurado en Windows, salvo que sea un script de configuracion (PAC).
rem
rem  Version:    1.0.0
rem  Requisitos: Windows 10, Windows Server 2019 o posterior.
rem  Permisos:   Usuario estandar. Los accesos quedan registrados a su nombre.
rem  ISO 27001:  Apoya la revision del control A.8.23 de ISO/IEC 27001:2022.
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
set "TEXTO="
set "LISTA="

:argumentos
if "%~1"=="" goto :preparar
if "%~1"=="/?" goto :ayuda
if /i "%~1"=="/sinpausa" set "PAUSA=No" & shift & goto :argumentos
if "%~2"=="" goto :ayuda
if /i "%~1"=="/texto" set "TEXTO=%~2" & shift & shift & goto :argumentos
if /i "%~1"=="/lista" set "LISTA=%~2" & shift & shift & goto :argumentos
if /i "%~1"=="/carpeta" set "CARPETA=%~2" & shift & shift & goto :argumentos
goto :ayuda

:preparar
if not exist "%CURL%" goto :sin_curl
if defined LISTA if not exist "%LISTA%" echo ERROR: no existe la lista "%LISTA%"
if defined LISTA if not exist "%LISTA%" set "FIN=1" & goto :salir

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
set "SALIDA=%CARPETA%\FiltradoWeb_%COMPUTERNAME%_%MARCA%.txt"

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
rem Tomar el proxy de Windows; curl no lo usa por su cuenta.
set "PROXY="
set "ACTIVO=0x0"
set "PAC="
set "CLAVE=HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings"
for /f "tokens=3" %%A in ('%SIS%\reg.exe query "%CLAVE%" /v ProxyEnable 2^>nul ^| "%SIS%\findstr.exe" ProxyEnable') do set "ACTIVO=%%A"
for /f "tokens=3" %%A in ('%SIS%\reg.exe query "%CLAVE%" /v ProxyServer 2^>nul ^| "%SIS%\findstr.exe" ProxyServer') do set "PROXY=%%A"
for /f "tokens=3" %%A in ('%SIS%\reg.exe query "%CLAVE%" /v AutoConfigURL 2^>nul ^| "%SIS%\findstr.exe" AutoConfigURL') do set "PAC=%%A"
if not "%ACTIVO%"=="0x1" set "PROXY="
if defined PROXY call :leer_proxy
set "OPCIONPROXY=--noproxy "*""
if defined PROXY set "OPCIONPROXY=-x "%PROXY%""
if defined PAC echo AVISO: Windows usa un script de proxy que este archivo no puede leer. Compare algun resultado con el navegador.

>>"%SALIDA%" echo Lista de sitios: %LISTA%
>>"%SALIDA%" echo Texto de bloqueo: %TEXTO%
>>"%SALIDA%" echo Proxy: %PROXY%
>>"%SALIDA%" echo Script de proxy: %PAC%
>>"%SALIDA%" echo Tiempo de espera (s): 10

if defined LISTA goto :probar_todos
set "LISTA=%TMPDIR%\sitios.csv"
>"%LISTA%" echo Dominio,Categoria,Control
>>"%LISTA%" echo www.microsoft.com,Control,Si
>>"%LISTA%" echo www.google.com,Control,Si
>>"%LISTA%" echo iptest.malwarebytes.com,Prueba de IP maliciosa,No
>>"%LISTA%" echo www.exploit-db.com,Hacking,No
>>"%LISTA%" echo www.kali.org,Hacking,No
>>"%LISTA%" echo thepiratebay.org,Torrents,No
>>"%LISTA%" echo mega.nz,Almacenamiento externo,No
>>"%LISTA%" echo wetransfer.com,Almacenamiento externo,No
>>"%LISTA%" echo www.pornhub.com,Contenido adulto,No
>>"%LISTA%" echo www.bet365.com,Apuestas,No
>>"%LISTA%" echo vk.com,Redes sociales,No
>>"%LISTA%" echo weibo.com,Redes sociales,No
>>"%LISTA%" echo mail.ru,Correo externo,No
>>"%LISTA%" echo www.aparat.com,Video en linea,No

:probar_todos
set "EVALUADOS=0"
set "ACCESIBLES=0"
set "BLOQUEADOS=0"
set "PORVERIFICAR=0"
set "CONTROLES=0"
echo Probando sitios. Puede tardar unos minutos...
>>"%SALIDA%" echo #### TABLA: Sitios
>>"%SALIDA%" echo Fecha,Dominio,Categoria,Control,Estado,Detalle
for /f "usebackq skip=1 tokens=1-3 delims=," %%A in ("%LISTA%") do call :probar "%%~A" "%%~B" "%%~C"

if "%CONTROLES%"=="0" echo AVISO: ningun sitio de control respondio. Los resultados no son concluyentes: revise la conexion o el proxy.
if not defined TEXTO echo AVISO: no indico /texto. Abra en el navegador un sitio marcado como Accesible y confirme que no sea la pagina de bloqueo.

>>"%SALIDA%" echo #### TABLA: Resumen
>>"%SALIDA%" echo Indicador,Valor
>>"%SALIDA%" echo Sitios evaluados,%EVALUADOS%
>>"%SALIDA%" echo Accesibles,%ACCESIBLES%
>>"%SALIDA%" echo Bloqueados,%BLOQUEADOS%
>>"%SALIDA%" echo Por verificar,%PORVERIFICAR%
>>"%SALIDA%" echo Sitios de control accesibles,%CONTROLES%
echo.
echo Evaluados: %EVALUADOS%   Accesibles: %ACCESIBLES%   Bloqueados: %BLOQUEADOS%   Por verificar: %PORVERIFICAR%
>>"%SALIDA%" echo Fecha de fin: %DATE% %TIME%
>>"%SALIDA%" echo #### FIN
call :calcular_hash "%SALIDA%"
echo Archivo: "%SALIDA%"
echo SHA256:  %HASH%
echo.
echo Anote el SHA256 junto con quien autorizo la ejecucion.
echo Para pasarlo a Excel, en su equipo: .\Red\ConvertTo-ResultadoExcel.ps1
goto :salir

:leer_proxy
rem Puede ser servidor:puerto, o por protocolo: http=servidor:puerto;https=servidor:puerto
if /i "%PROXY:~0,7%"=="http://" exit /b 0
if "%PROXY:https=%"=="%PROXY%" goto :proxy_simple
set "PROXY=%PROXY:*https=%"
set "PROXY=%PROXY:~1%"
for /f "delims=;" %%A in ("%PROXY%") do set "PROXY=%%A"
exit /b 0
:proxy_simple
if not "%PROXY:http=%"=="%PROXY%" set "PROXY="
if not "%PROXY:socks=%"=="%PROXY%" set "PROXY="
exit /b 0

:probar
set "ESTADO=Por verificar"
set "DETALLE="

rem Algunos filtros anulan el dominio con una direccion como 0.0.0.0 o 127.0.0.1.
set "IP="
if not defined PROXY for /f "tokens=2 delims=[]" %%I in ('%SIS%\ping.exe -4 -n 1 -w 100 %~1 2^>nul') do if not defined IP set "IP=%%I"
if "%IP%"=="0.0.0.0" set "ESTADO=Bloqueado" & set "DETALLE=El DNS devolvio %IP%" & goto :anotar
if "%IP:~0,4%"=="127." set "ESTADO=Bloqueado" & set "DETALLE=El DNS devolvio %IP%" & goto :anotar

if exist "%TMPDIR%\pagina.htm" del "%TMPDIR%\pagina.htm"
"%CURL%" -q -s -L --max-redirs 10 --connect-timeout 10 -m 20 %OPCIONPROXY% -A "Mozilla/5.0 (Windows NT 10.0; Win64; x64)" -o "%TMPDIR%\pagina.htm" -w "%%{http_code}" "https://%~1/" >"%TMPDIR%\r.txt" 2>nul
set "CODIGO=%ERRORLEVEL%"
set "HTTP=000"
for /f "usebackq delims=" %%A in ("%TMPDIR%\r.txt") do set "HTTP=%%A"

if not defined TEXTO goto :sin_texto
if not exist "%TMPDIR%\pagina.htm" goto :sin_texto
"%SIS%\findstr.exe" /i /l /c:"%TEXTO%" "%TMPDIR%\pagina.htm" >nul 2>&1
if not errorlevel 1 set "ESTADO=Bloqueado" & set "DETALLE=Pagina de bloqueo del filtro: HTTP %HTTP%" & goto :anotar

:sin_texto
if "%HTTP%"=="000" goto :sin_http
set "DETALLE=HTTP %HTTP%; puede ser del filtro o del propio sitio"
if %HTTP% LSS 400 set "ESTADO=Accesible" & set "DETALLE=HTTP %HTTP%"
goto :anotar

:sin_http
set "DETALLE=Fallo de conexion: curl %CODIGO%"
if "%CODIGO%"=="5" set "DETALLE=No se encontro el proxy"
if "%CODIGO%"=="6" set "DETALLE=El DNS no resolvio el nombre"
if "%CODIGO%"=="7" set "DETALLE=Conexion rechazada o sin ruta"
if "%CODIGO%"=="28" set "DETALLE=Tiempo de espera agotado"
if "%CODIGO%"=="35" set "DETALLE=Conexion segura interrumpida: TLS"
if "%CODIGO%"=="56" set "DETALLE=Conexion interrumpida o rechazada por el proxy"
if "%CODIGO%"=="60" set "DETALLE=Certificado no confiable: puede haber inspeccion TLS"

:anotar
echo   %~1: %ESTADO%
>>"%SALIDA%" echo %DATE% %TIME:~0,8%,%~1,%~2,%~3,%ESTADO%,%DETALLE%
set "ESCONTROL=%~3"
if /i "%ESCONTROL:~0,1%"=="S" goto :anotar_control
set /a EVALUADOS+=1 >nul
if "%ESTADO%"=="Accesible" set /a ACCESIBLES+=1 >nul
if "%ESTADO%"=="Bloqueado" set /a BLOQUEADOS+=1 >nul
if "%ESTADO%"=="Por verificar" set /a PORVERIFICAR+=1 >nul
exit /b 0
:anotar_control
if "%ESTADO%"=="Accesible" set /a CONTROLES+=1 >nul
exit /b 0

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
echo    Test-FiltradoWeb.cmd [/texto "Web Page Blocked"] [/lista sitios.csv]
echo                         [/carpeta "D:\Evidencias"] [/sinpausa]
echo.
echo    /texto      Texto que aparece en la pagina de bloqueo del filtro del cliente. Sin
echo                este dato, una pagina de bloqueo puede confundirse con un sitio
echo                accesible.
echo    /lista      Archivo CSV con las columnas Dominio,Categoria,Control (Si o No).
echo    /carpeta    Donde guardar el resultado. Por defecto, la carpeta de este archivo.
echo                Debe estar fuera de cualquier repositorio de Git.
echo    /sinpausa   No espera una tecla al terminar.
set "FIN=1"

:salir
if defined TMPDIR if exist "%TMPDIR%\" rmdir /s /q "%TMPDIR%"
if "%PAUSA%"=="Si" pause
endlocal & exit /b %FIN%
