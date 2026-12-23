@echo off
rem ============================================================================
rem  Test-SegregacionRed.cmd
rem
rem  Comprueba que puertos TCP de otras redes internas se ven desde este equipo. Hace
rem  una prueba equivalente a Test-SegregacionRed.ps1 sin usar PowerShell. Solo abre y
rem  cierra conexiones con curl.exe, incluido en Windows: no envia datos a los servicios.
rem
rem  Uso:
rem    Test-SegregacionRed.cmd [/origen "Red de usuarios"]
rem                            [/destino "192.168.10.0/24,10.0.5.10-50"]
rem                            [/excluir "192.168.10.1"] [/puertos "22,445,3389"]
rem                            [/permitidos "443"] [/exhaustivo] [/publicas]
rem                            [/carpeta "D:\Evidencias"] [/sinpausa]
rem
rem    Si faltan el origen o el destino, los pregunta. CMD no puede mostrar ventanas.
rem
rem    /destino     Redes /22 a /32, rangos o direcciones. Maximo: 1024 direcciones.
rem    /excluir     Direcciones que no se tocaran, con el mismo formato.
rem    /permitidos  Puertos que si deben verse, segun la politica del cliente.
rem    /exhaustivo  Prueba todos los puertos en todas las direcciones, sin deteccion.
rem    /publicas    Acepta direcciones no privadas que el cliente use en su red interna.
rem    /carpeta     Donde guardar el resultado. Por defecto, la carpeta de este archivo.
rem                 Debe estar fuera de cualquier repositorio de Git.
rem    /sinpausa    No espera una tecla al terminar.
rem
rem  Trabaja en dos pasos: detecta los equipos con seis puertos comunes y luego prueba la
rem  lista completa solo en los detectados. A diferencia de la version de PowerShell, no
rem  usa ping, no busca nombres en el DNS ni avisa si el destino esta en el mismo segmento
rem  que este equipo; en ese caso la prueba no demuestra la segregacion entre redes.
rem
rem  Estado de cada puerto:
rem    Abierto        Se establecio la conexion.
rem    Rechazado      Hubo un rechazo, o la red informo que el destino es inalcanzable.
rem                   curl no permite distinguirlos: confirme estos casos.
rem    Sin respuesta  Se agoto el tiempo. Suele indicar que un firewall lo descarto.
rem
rem  Version:    1.0.0
rem  Requisitos: Windows 10, Windows Server 2019 o posterior. No requiere instalar nada.
rem  Permisos:   Usuario estandar.
rem  ISO 27001:  Apoya la revision de los controles A.8.20 y A.8.22 de
rem              ISO/IEC 27001:2022.
rem  Uso en clientes: ejecutar solo con autorizacion documentada. Si PowerShell esta
rem              bloqueado por politica, la autorizacion debe incluir el uso de este
rem              archivo. Si tambien esta bloqueado, detengase y pida una via autorizada.
rem              Un IDS o EDR puede detectar la prueba: avise antes al equipo de seguridad.
rem
rem  Este archivo no lleva tildes para que se lea bien en cualquier consola.
rem ============================================================================

if "%~1"=="/lote" goto :lote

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
set "REDORIGEN="
set "DESTINO="
set "EXCLUIR="
set "PERMITIDOS="
set "EXHAUSTIVO=No"
set "PUBLICAS=No"
set "PUERTOS=21,22,23,111,135,139,389,445,1433,1521,2049,3306,3389,5432,5900,5985,5986,6379,9090,10000,27017"
set "DETECCION=22,80,135,443,445,3389"
set "SIMULTANEAS=50"
set "INCOMPLETO="

:argumentos
if "%~1"=="" goto :preparar
if "%~1"=="/?" goto :ayuda
if /i "%~1"=="/sinpausa" set "PAUSA=No" & shift & goto :argumentos
if /i "%~1"=="/exhaustivo" set "EXHAUSTIVO=Si" & shift & goto :argumentos
if /i "%~1"=="/publicas" set "PUBLICAS=Si" & shift & goto :argumentos
if "%~2"=="" goto :ayuda
if /i "%~1"=="/origen" set "REDORIGEN=%~2" & shift & shift & goto :argumentos
if /i "%~1"=="/destino" set "DESTINO=%~2" & shift & shift & goto :argumentos
if /i "%~1"=="/excluir" set "EXCLUIR=%~2" & shift & shift & goto :argumentos
if /i "%~1"=="/puertos" set "PUERTOS=%~2" & shift & shift & goto :argumentos
if /i "%~1"=="/permitidos" set "PERMITIDOS=%~2" & shift & shift & goto :argumentos
if /i "%~1"=="/carpeta" set "CARPETA=%~2" & shift & shift & goto :argumentos
goto :ayuda

:preparar
if not exist "%CURL%" goto :sin_curl
call :elegir_protocolo
if not defined PROTOCOLO goto :sin_protocolo

rem Un curl reciente prueba todo en un solo proceso. Con uno anterior se reparte el trabajo
rem entre varios procesos de curl; tarda un poco mas y da los mismos resultados.
set "METODO=varios procesos"
if not "%PROTOCOLO%"=="imap" goto :metodo_listo
"%CURL%" -q -s -Z --parallel-immediate -m 1 --noproxy "*" -w "%%{exitcode}\n" "imap://127.0.0.1:1" 2>nul | "%SIS%\findstr.exe" "1 2 3 4 5 6 7 8 9" >nul
if not errorlevel 1 set "METODO=un proceso"
:metodo_listo
echo Metodo: curl %VERSIONCURL%, %METODO%

if not defined REDORIGEN set /p "REDORIGEN=Red desde donde se ejecuta (ej.: Red de usuarios): "
if not defined DESTINO set /p "DESTINO=Redes de destino (ej.: 192.168.10.0/24,10.0.5.10-50): "
if not defined REDORIGEN goto :ayuda
if not defined DESTINO goto :ayuda

set "INVALIDO="
for %%P in (%PUERTOS%) do call :validar_puerto %%P
if defined PERMITIDOS for %%P in (%PERMITIDOS%) do call :validar_puerto %%P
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
set "SALIDA=%CARPETA%\SegregacionRed_%COMPUTERNAME%_%MARCA%.txt"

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
rem --- Direcciones ------------------------------------------------------------
rem Las excluidas y las de este equipo se marcan antes de armar la lista.
set "LOCALES="
for /f "tokens=2 delims=:" %%A in ('%SIS%\ipconfig.exe ^| "%SIS%\findstr.exe" /c:"IPv4"') do for %%B in (%%A) do call :marcar_local %%B
set "TOTAL=0"
set "MODO=excluir"
if defined EXCLUIR for %%R in (%EXCLUIR%) do if not defined INVALIDO call :expandir "%%~R"
set "MODO=agregar"
type nul >"%TMPDIR%\equipos.txt"
for %%R in (%DESTINO%) do if not defined INVALIDO call :expandir "%%~R"
if defined INVALIDO goto :red_invalida
for /f "usebackq" %%A in ("%TMPDIR%\equipos.txt") do set /a TOTAL+=1 >nul
if "%TOTAL%"=="0" set "INVALIDO=la lista quedo sin direcciones" & goto :red_invalida
if %TOTAL% GTR 1024 set "INVALIDO=son %TOTAL% direcciones y el maximo es 1024; divida la prueba" & goto :red_invalida

>>"%SALIDA%" echo Red de origen: %REDORIGEN%
>>"%SALIDA%" echo Direcciones del equipo: %LOCALES%
>>"%SALIDA%" echo Redes de destino: %DESTINO%
>>"%SALIDA%" echo Direcciones excluidas: %EXCLUIR%
>>"%SALIDA%" echo Puertos: %PUERTOS%
>>"%SALIDA%" echo Puertos permitidos: %PERMITIDOS%
>>"%SALIDA%" echo Tiempo de espera (ms): 3000
>>"%SALIDA%" echo Conexiones simultaneas: %SIMULTANEAS%
>>"%SALIDA%" echo Modo exhaustivo: %EXHAUSTIVO%
>>"%SALIDA%" echo Metodo: curl %VERSIONCURL%; %METODO%

rem Tipo y nombre de los puertos conocidos.
for %%P in (21,111,139,445,2049) do set "TIPO_%%P=Archivos"
for %%P in (22,23,135,3389,5900,5985,5986,9090,10000) do set "TIPO_%%P=Administracion"
for %%P in (1433,1521,3306,5432,6379,27017) do set "TIPO_%%P=Base de datos"
set "TIPO_389=Directorio"
set "SRV_21=FTP"
set "SRV_22=SSH"
set "SRV_23=Telnet"
set "SRV_111=RPC de Unix"
set "SRV_135=RPC de Windows"
set "SRV_139=NetBIOS"
set "SRV_389=LDAP"
set "SRV_445=SMB"
set "SRV_1433=SQL Server"
set "SRV_1521=Oracle"
set "SRV_2049=NFS"
set "SRV_3306=MySQL o MariaDB"
set "SRV_3389=RDP"
set "SRV_5432=PostgreSQL"
set "SRV_5900=VNC"
set "SRV_5985=WinRM HTTP"
set "SRV_5986=WinRM HTTPS"
set "SRV_6379=Redis"
set "SRV_9090=Consola web de administracion"
set "SRV_10000=Webmin"
set "SRV_27017=MongoDB"
if defined PERMITIDOS for %%P in (%PERMITIDOS%) do set "PERMITIDO_%%P=Si"
rem Quitar los puertos repetidos.
set "NUMPUERTOS=0"
set "LISTAPUERTOS="
for %%P in (%PUERTOS%) do call :sumar_puerto %%P
set "PUERTOS=%LISTAPUERTOS%"

rem --- Deteccion --------------------------------------------------------------
type nul >"%TMPDIR%\resultado1.txt"
if "%EXHAUSTIVO%"=="Si" copy /y "%TMPDIR%\equipos.txt" "%TMPDIR%\detectados.txt" >nul
if "%EXHAUSTIVO%"=="Si" goto :probar_puertos

echo Detectando equipos en %TOTAL% direcciones...
call :escanear equipos.txt "%DETECCION%" resultado1.txt
type nul >"%TMPDIR%\detectados.txt"
for /f "usebackq tokens=2,4,5,6 delims=:/|" %%A in ("%TMPDIR%\resultado1.txt") do call :detectar %%A %%B %%C %%D

:probar_puertos
set "DETECTADOS=0"
for /f "usebackq" %%A in ("%TMPDIR%\detectados.txt") do set /a DETECTADOS+=1 >nul
type nul >"%TMPDIR%\resultado2.txt"
if "%DETECTADOS%"=="0" echo AVISO: no se detecto ningun equipo. Confirme el rango con el cliente.
if "%DETECTADOS%"=="0" goto :evaluar

rem No se repiten los puertos que ya se probaron al detectar.
set "PENDIENTES="
for %%P in (%PUERTOS%) do call :pendiente %%P
echo Probando puertos en %DETECTADOS% direcciones...
if defined PENDIENTES call :escanear detectados.txt "%PENDIENTES%" resultado2.txt

rem --- Evaluacion -------------------------------------------------------------
:evaluar
set "ABIERTOS=0"
set "ADMIN=0"
set "REVISION=0"
set "RECHAZADOS=0"
set "PROBADOS=0"
echo Guardando resultados. En redes grandes puede tardar unos minutos...
>>"%SALIDA%" echo #### TABLA: Resultados
>>"%SALIDA%" echo RedOrigen,IPDestino,Puerto,Servicio,Tipo,Estado,Evaluacion
copy /b "%TMPDIR%\resultado1.txt"+"%TMPDIR%\resultado2.txt" "%TMPDIR%\todos.txt" >nul
for %%P in (%PUERTOS%) do call :evaluar_puerto %%P

>>"%SALIDA%" echo #### TABLA: Equipos
>>"%SALIDA%" echo IP,Deteccion
for /f "usebackq" %%A in ("%TMPDIR%\equipos.txt") do call :equipo %%A

set "TEXTODETECTADOS=%DETECTADOS%"
if "%EXHAUSTIVO%"=="Si" set "TEXTODETECTADOS=No evaluado (modo exhaustivo)"
>>"%SALIDA%" echo #### TABLA: Resumen
>>"%SALIDA%" echo Indicador,Valor
>>"%SALIDA%" echo Direcciones evaluadas,%TOTAL%
>>"%SALIDA%" echo Equipos detectados,%TEXTODETECTADOS%
>>"%SALIDA%" echo Puertos probados por equipo,%NUMPUERTOS%
>>"%SALIDA%" echo Puertos abiertos,%ABIERTOS%
>>"%SALIDA%" echo Puertos de administracion visibles,%ADMIN%
>>"%SALIDA%" echo Otros puertos abiertos por revisar,%REVISION%
>>"%SALIDA%" echo Puertos rechazados por confirmar,%RECHAZADOS%
set /a ESPERADOS=DETECTADOS*NUMPUERTOS >nul
if not "%PROBADOS%"=="%ESPERADOS%" set "INCOMPLETO=Si"
if defined INCOMPLETO echo AVISO: faltan respuestas; un antivirus o EDR pudo detener la prueba. No use este resultado como evidencia: repita la prueba.
if defined INCOMPLETO >>"%SALIDA%" echo Prueba incompleta: repitala,%PROBADOS% de %ESPERADOS%
echo.
echo Equipos detectados: %TEXTODETECTADOS%
echo Puertos abiertos: %ABIERTOS%   Administracion visible: %ADMIN%   Por revisar: %REVISION%
>>"%SALIDA%" echo Fecha de fin: %DATE% %TIME%
>>"%SALIDA%" echo #### FIN
call :calcular_hash "%SALIDA%"
echo Archivo: "%SALIDA%"
echo SHA256:  %HASH%
echo.
echo Anote el SHA256 junto con quien autorizo la ejecucion.
echo Para pasarlo a Excel, en su equipo: .\Red\ConvertTo-ResultadoExcel.ps1
goto :salir

:marcar_local
set "NOPROBAR_%1=Si"
if defined LOCALES set "LOCALES=%LOCALES%, %1"
if not defined LOCALES set "LOCALES=%1"
exit /b 0

:sumar_puerto
if defined PEDIDO_%1 exit /b 0
set "PEDIDO_%1=Si"
set /a NUMPUERTOS+=1 >nul
if defined LISTAPUERTOS set "LISTAPUERTOS=%LISTAPUERTOS%,%1"
if not defined LISTAPUERTOS set "LISTAPUERTOS=%1"
exit /b 0

:pendiente
if "%EXHAUSTIVO%"=="No" for %%D in (%DETECCION%) do if "%%D"=="%1" exit /b 0
if defined PENDIENTES set "PENDIENTES=%PENDIENTES%,%1"
if not defined PENDIENTES set "PENDIENTES=%1"
exit /b 0

rem Agrega o excluye las direcciones de una red, un rango o una direccion.
:expandir
set "TEXTORED=%~1"
set "MASCARA="
set "ULTIMO="
set "BASE=%TEXTORED%"
if not "%TEXTORED:/=%"=="%TEXTORED%" for /f "tokens=1,2 delims=/" %%A in ("%TEXTORED%") do (
    set "BASE=%%A"
    set "MASCARA=%%B"
)
if not "%TEXTORED:-=%"=="%TEXTORED%" for /f "tokens=1,2 delims=-" %%A in ("%TEXTORED%") do (
    set "BASE=%%A"
    set "ULTIMO=%%B"
)
set "O1="
set "O2="
set "O3="
set "O4="
set "O5="
for /f "tokens=1-5 delims=." %%A in ("%BASE%") do (
    set "O1=%%A"
    set "O2=%%B"
    set "O3=%%C"
    set "O4=%%D"
    set "O5=%%E"
)
if defined O5 set "INVALIDO=%TEXTORED% no es una red valida" & exit /b 0
if not defined O4 set "INVALIDO=%TEXTORED% no es una red valida" & exit /b 0
for %%O in (%O1% %O2% %O3% %O4% %MASCARA% %ULTIMO%) do call :validar_octeto %%O
if defined INVALIDO set "INVALIDO=%TEXTORED% no es una red valida" & exit /b 0
if "%MODO%"=="agregar" call :validar_privada
if defined INVALIDO exit /b 0
set "PRIMERC=%O3%"
set "ULTIMOC=%O3%"
set "PRIMERD=%O4%"
set "ULTIMOD=%O4%"
if defined ULTIMO goto :expandir_rango
if not defined MASCARA goto :expandir_lista
if %MASCARA% LSS 22 set "INVALIDO=%TEXTORED% (use una mascara de /22 a /32)" & exit /b 0
if %MASCARA% GTR 32 set "INVALIDO=%TEXTORED% no es una red valida" & exit /b 0
if %MASCARA% LSS 24 goto :expandir_grande
set /a "TAMANO=1<<(32-MASCARA)" >nul
set /a "PRIMERD=O4/TAMANO*TAMANO" >nul
set /a "ULTIMOD=PRIMERD+TAMANO-1" >nul
rem Se omiten la direccion de red y la de difusion.
if %MASCARA% LEQ 30 set /a PRIMERD+=1 >nul
if %MASCARA% LEQ 30 set /a ULTIMOD-=1 >nul
goto :expandir_lista
:expandir_grande
set /a "TAMANO=1<<(24-MASCARA)" >nul
set /a "PRIMERC=O3/TAMANO*TAMANO" >nul
set /a "ULTIMOC=PRIMERC+TAMANO-1" >nul
set "PRIMERD=1"
set "ULTIMOD=254"
goto :expandir_lista
:expandir_rango
set "ULTIMOD=%ULTIMO%"
if %ULTIMO% LSS %O4% set "INVALIDO=%TEXTORED% no es una red valida" & exit /b 0
:expandir_lista
for /L %%C in (%PRIMERC%,1,%ULTIMOC%) do for /L %%D in (%PRIMERD%,1,%ULTIMOD%) do call :%MODO% %O1%.%O2%.%%C.%%D
exit /b 0

:excluir
set "NOPROBAR_%1=Si"
exit /b 0

:agregar
if defined NOPROBAR_%1 exit /b 0
rem Se marca para no repetirla si aparece en otra red de la lista.
set "NOPROBAR_%1=Si"
>>"%TMPDIR%\equipos.txt" echo %1
exit /b 0

:validar_octeto
set "RESTO="
for /f "delims=0123456789" %%X in ("%~1") do set "RESTO=%%X"
if defined RESTO set "INVALIDO=Si" & exit /b 0
set "RESTO=%~1"
if "%RESTO:~0,1%"=="0" if not "%RESTO%"=="0" set "INVALIDO=Si" & exit /b 0
if %~1 GTR 255 set "INVALIDO=Si"
exit /b 0

:validar_privada
if "%PUBLICAS%"=="Si" exit /b 0
if "%O1%"=="10" exit /b 0
if "%O1%"=="127" exit /b 0
if "%O1%.%O2%"=="192.168" exit /b 0
if "%O1%"=="172" if %O2% GEQ 16 if %O2% LEQ 31 exit /b 0
if "%O1%"=="100" if %O2% GEQ 64 if %O2% LEQ 127 exit /b 0
set "INVALIDO=%TEXTORED% no es una red privada; si es interna del cliente, agregue /publicas"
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

rem Prueba los puertos de una lista de equipos. Con imap o pop3, curl espera el saludo del
rem servidor y no envia datos.
:escanear
type nul >"%TMPDIR%\curl.txt"
for %%P in (%~2) do call :agregar_puerto %%P %~1
if "%METODO%"=="un proceso" "%CURL%" -q -s -Z --parallel-immediate --parallel-max %SIMULTANEAS% --connect-timeout 3 -m 4 --noproxy "*" -w "%%{url_effective}|%%{exitcode}|%%{time_connect}|%%{time_total}\n" -K "%TMPDIR%\curl.txt" 2>nul | "%SIS%\findstr.exe" "://" >"%TMPDIR%\%~3"
if not "%METODO%"=="un proceso" call :escanear_lotes "%TMPDIR%\%~3"

rem Si faltan respuestas, el resultado no sirve como evidencia: se avisa y se registra.
set "ESPERADAS=0"
set "RECIBIDAS=0"
for /f "usebackq" %%A in ("%TMPDIR%\curl.txt") do set /a ESPERADAS+=1 >nul
for /f "usebackq" %%A in ("%TMPDIR%\%~3") do set /a RECIBIDAS+=1 >nul
if not "%ESPERADAS%"=="%RECIBIDAS%" set "INCOMPLETO=Si"
exit /b 0

:agregar_puerto
set "PROTO=%PROTOCOLO%"
if "%PROTO%"=="imap" if "%1"=="143" set "PROTO=pop3"
for /f "usebackq" %%H in ("%TMPDIR%\%2") do >>"%TMPDIR%\curl.txt" echo url = "%PROTO%://%%H:%1"
exit /b 0

rem Reparte las conexiones en lotes y ejecuta un curl por lote, todos a la vez.
:escanear_lotes
del /q "%TMPDIR%\lote_*" >nul 2>&1
set "LOTES=0"
set "TURNO=0"
set "RONDAS=1"
set "VUELTAS=0"
for /f "usebackq delims=" %%L in ("%TMPDIR%\curl.txt") do call :repartir %%L
for /L %%N in (1,1,%LOTES%) do start "" /b "%COMSPEC%" /c call "%PROPIO%" /lote %%N "%TMPDIR%"
rem Cada vuelta dura un segundo o mas. Si un proceso no termina a tiempo, se sigue sin el.
set /a MAXVUELTAS=RONDAS*5+30 >nul
:esperar_lotes
"%SIS%\ping.exe" -n 2 127.0.0.1 >nul
set "TERMINADOS=0"
for /f %%F in ('dir /b "%TMPDIR%\lote_fin_*" 2^>nul') do set /a TERMINADOS+=1 >nul
set /a VUELTAS+=1 >nul
if %VUELTAS% GTR %MAXVUELTAS% goto :reunir_lotes
if %TERMINADOS% LSS %LOTES% goto :esperar_lotes
:reunir_lotes
type nul >"%~1"
for /L %%N in (1,1,%LOTES%) do if exist "%TMPDIR%\lote_res_%%N.txt" type "%TMPDIR%\lote_res_%%N.txt" >>"%~1"
exit /b 0

:repartir
set /a TURNO+=1 >nul
if %TURNO% GTR %SIMULTANEAS% set /a RONDAS+=1 >nul
if %TURNO% GTR %SIMULTANEAS% set "TURNO=1"
if %TURNO% GTR %LOTES% set "LOTES=%TURNO%"
>>"%TMPDIR%\lote_url_%TURNO%.txt" echo %*
exit /b 0

rem Cada lote corre en su propia ventana de CMD oculta, iniciada por este mismo archivo.
:lote
"%SystemRoot%\System32\curl.exe" -q -s --connect-timeout 3 -m 4 --noproxy "*" -w "%%{url_effective}|7|%%{time_connect}|%%{time_total}\n" -K "%~3\lote_url_%2.txt" <nul 2>nul | "%SystemRoot%\System32\findstr.exe" "://" >"%~3\lote_res_%2.txt"
>"%~3\lote_fin_%2.txt" echo listo
exit /b 0

rem Define ESTADO a partir del codigo de curl, el tiempo de conexion y el tiempo total.
:leer_estado
set "ESTADO=Sin respuesta"
set "CONECTO=%~2"
set "CONECTO=%CONECTO:.=%"
set "CONECTO=%CONECTO:0=%"
if "%~1"=="0" set "ESTADO=Abierto"
if defined CONECTO set "ESTADO=Abierto"
if "%ESTADO%"=="Abierto" exit /b 0
if not "%~1"=="7" exit /b 0
rem Algunas versiones de curl tambien usan el codigo 7 al agotarse los 3 segundos.
for /f "delims=." %%T in ("%~3") do if %%T LSS 3 set "ESTADO=Rechazado"
exit /b 0

:detectar
if defined DETECTADO_%1 exit /b 0
call :leer_estado %2 %3 %4
if "%ESTADO%"=="Sin respuesta" exit /b 0
set "DETECTADO_%1=Puerto TCP"
>>"%TMPDIR%\detectados.txt" echo %1
exit /b 0

:equipo
set "DETECCIONEQUIPO=No detectado"
if "%EXHAUSTIVO%"=="Si" set "DETECCIONEQUIPO=No evaluada"
if defined DETECTADO_%1 set "DETECCIONEQUIPO=Puerto TCP"
>>"%SALIDA%" echo %1,%DETECCIONEQUIPO%
exit /b 0

:evaluar_puerto
set "SERVICIO=Otro"
set "TIPO=Otro"
if defined SRV_%1 call set "SERVICIO=%%SRV_%1%%"
if defined TIPO_%1 call set "TIPO=%%TIPO_%1%%"
"%SIS%\findstr.exe" /l /c:":%1/|" "%TMPDIR%\todos.txt" >"%TMPDIR%\puerto.txt"
for /f "usebackq tokens=2-6 delims=:/|" %%A in ("%TMPDIR%\puerto.txt") do call :fila %%A %%B %%C %%D %%E
exit /b 0

:fila
if "%EXHAUSTIVO%"=="No" if not defined DETECTADO_%1 exit /b 0
call :leer_estado %3 %4 %5
set /a PROBADOS+=1 >nul
set "EVALUACION=Sin acceso"
if "%ESTADO%"=="Rechazado" set "EVALUACION=Rechazado por confirmar" & set /a RECHAZADOS+=1 >nul
if not "%ESTADO%"=="Abierto" goto :escribir_fila
set /a ABIERTOS+=1 >nul
set "EVALUACION=Abierto por revisar"
if "%TIPO%"=="Administracion" set "EVALUACION=Administracion visible"
if defined PERMITIDO_%2 set "EVALUACION=Permitido"
if "%EVALUACION%"=="Administracion visible" set /a ADMIN+=1 >nul
if "%EVALUACION%"=="Abierto por revisar" set /a REVISION+=1 >nul
if not "%EVALUACION%"=="Permitido" echo   %1 puerto %2 %SERVICIO%: %EVALUACION%
:escribir_fila
>>"%SALIDA%" echo %REDORIGEN%,%1,%2,%SERVICIO%,%TIPO%,%ESTADO%,%EVALUACION%
exit /b 0

:red_invalida
echo ERROR: %INVALIDO%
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
echo    Test-SegregacionRed.cmd [/origen "Red de usuarios"]
echo                            [/destino "192.168.10.0/24,10.0.5.10-50"]
echo                            [/excluir "192.168.10.1"] [/puertos "22,445,3389"]
echo                            [/permitidos "443"] [/exhaustivo] [/publicas]
echo                            [/carpeta "D:\Evidencias"] [/sinpausa]
echo.
echo    Si faltan el origen o el destino, los pregunta. CMD no puede mostrar ventanas.
echo.
echo    /destino     Redes /22 a /32, rangos o direcciones. Maximo: 1024 direcciones.
echo    /excluir     Direcciones que no se tocaran, con el mismo formato.
echo    /permitidos  Puertos que si deben verse, segun la politica del cliente.
echo    /exhaustivo  Prueba todos los puertos en todas las direcciones, sin deteccion.
echo    /publicas    Acepta direcciones no privadas que el cliente use en su red interna.
echo    /carpeta     Donde guardar el resultado. Por defecto, la carpeta de este archivo.
echo                 Debe estar fuera de cualquier repositorio de Git.
echo    /sinpausa    No espera una tecla al terminar.
set "FIN=1"

:salir
if defined TMPDIR if exist "%TMPDIR%\" rmdir /s /q "%TMPDIR%"
if "%PAUSA%"=="Si" pause
endlocal & exit /b %FIN%
