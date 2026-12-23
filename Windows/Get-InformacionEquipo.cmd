@echo off
rem ============================================================================
rem  Get-InformacionEquipo.cmd
rem
rem  Recopila informacion del equipo, sus administradores locales y el dominio en
rem  un archivo de texto. Ejecuta las mismas consultas que Get-InformacionEquipo.ps1
rem  sin usar PowerShell. Es de solo lectura: solo escribe el archivo de salida.
rem
rem  Uso:
rem    Get-InformacionEquipo.cmd [carpeta] [/omitirdominio] [/sinpausa]
rem
rem    carpeta          Donde guardar el resultado. Si se omite, se guarda en la misma
rem                     carpeta de este archivo. Debe estar fuera de cualquier
rem                     repositorio de Git.
rem    /omitirdominio   No ejecuta las consultas al dominio.
rem    /sinpausa        No espera una tecla al terminar.
rem
rem  Ejemplo:
rem    Get-InformacionEquipo.cmd "D:\Evidencias"
rem
rem  Para obtener el mismo libro de Excel, en el equipo del auditor:
rem    .\Get-InformacionEquipo.ps1 -ConvertirTexto
rem
rem  Version:    1.0.0
rem  Requisitos: Windows 10 o Windows Server 2016, o posterior.
rem  Permisos:   Usuario estandar. El dominio requiere una cuenta del dominio.
rem  ISO 27001:  Apoya la revision de los controles A.5.18, A.8.2 y A.8.9 de
rem              ISO/IEC 27001:2022.
rem  Uso en clientes: ejecutar solo con autorizacion documentada. Si PowerShell esta
rem              bloqueado por politica, la autorizacion debe incluir el uso de este
rem              archivo. Si tambien esta bloqueado, detengase y pida una via autorizada.
rem              Un EDR puede generar alertas: avise antes al equipo de seguridad.
rem
rem  Este archivo no lleva tildes para que se lea bien en cualquier consola.
rem ============================================================================

setlocal EnableExtensions DisableDelayedExpansion
set "VERSION=1.0.0"
set "SIS=%SystemRoot%\System32"
set "CARPETA="
rem Se guardan ahora porque shift cambia el valor de %%0.
set "PROPIO=%~f0"
set "NOMBRE=%~nx0"
set "ORIGEN=%~dp0"
set "OMITIR=No"
set "PAUSA=Si"
set "CONSULTAS=0"
set "ERRORES=0"
set "FIN=0"

:argumentos
if "%~1"=="" goto :preparar
if "%~1"=="/?" goto :ayuda
if /i "%~1"=="/omitirdominio" set "OMITIR=Si" & shift & goto :argumentos
if /i "%~1"=="/sinpausa" set "PAUSA=No" & shift & goto :argumentos
if defined CARPETA goto :ayuda
set "CARPETA=%~1"
shift
goto :argumentos

:preparar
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
set "SALIDA=%CARPETA%\InformacionEquipo_%COMPUTERNAME%_%MARCA%.txt"

rem La pagina de codigos permite leer bien las tildes al convertir el archivo.
set "PAGINA="
for /f "tokens=2 delims=:" %%C in ('%SIS%\chcp.com') do set "PAGINA=%%C"
set "PAGINA=%PAGINA: =%"
set "PAGINA=%PAGINA:.=%"

set "FORMATO=No disponible"
for /f "tokens=2,*" %%A in ('%SIS%\reg.exe query "HKCU\Control Panel\International" /v sShortDate 2^>nul') do set "FORMATO=%%B"

call :calcular_hash "%PROPIO%"

>"%SALIDA%" echo #### INFORMACION DEL EQUIPO
if errorlevel 1 goto :sin_carpeta
>>"%SALIDA%" echo Script: %NOMBRE%
>>"%SALIDA%" echo Version: %VERSION%
>>"%SALIDA%" echo SHA256 del script: %HASH%
>>"%SALIDA%" echo Equipo: %COMPUTERNAME%
>>"%SALIDA%" echo Usuario: %USERDOMAIN%\%USERNAME%
>>"%SALIDA%" echo Fecha de inicio: %DATE% %TIME%
>>"%SALIDA%" echo Formato de fecha: %FORMATO%
>>"%SALIDA%" echo Pagina de codigos: %PAGINA%
>>"%SALIDA%" echo Omitir dominio: %OMITIR%
>>"%SALIDA%" echo Autorizado por: (completar)

echo Recopilando informacion. Puede tardar unos minutos...

rem --- Equipo -----------------------------------------------------------------
set "ORDEN=whoami.exe /all"
call :consulta "Usuario actual"
set "ORDEN=systeminfo.exe"
call :consulta "Sistema"
set "ORDEN=ipconfig.exe /all"
call :consulta "Configuracion de red"
set "ORDEN=net.exe user"
call :consulta "Usuarios locales"

rem El nombre del grupo depende del idioma de Windows.
set "GRUPO=Administrators"
%SIS%\net.exe localgroup "Administradores" >nul 2>&1
if not errorlevel 1 set "GRUPO=Administradores"
set "ORDEN=net.exe localgroup "%GRUPO%""
call :consulta "Administradores locales"
set "ORDEN=net.exe share"
call :consulta "Carpetas compartidas"
set "ORDEN=netstat.exe -ano"
call :consulta "Conexiones de red"

rem --- Dominio ----------------------------------------------------------------
if "%OMITIR%"=="Si" goto :terminar
if not defined USERDNSDOMAIN echo AVISO: la sesion no es de una cuenta del dominio. Se guarda solo la informacion local.
if not defined USERDNSDOMAIN goto :terminar

set "ORDEN=net.exe accounts /domain"
call :consulta "Politica de cuentas"
set "ORDEN=net.exe user /domain"
call :consulta "Usuarios del dominio"
set "ORDEN=net.exe group /domain"
call :consulta "Grupos del dominio"
set "ORDEN=nltest.exe /dclist:%USERDNSDOMAIN%"
call :consulta "Controladores de dominio"

set "GRUPO=Domain Admins"
%SIS%\net.exe group "Admins. del dominio" /domain >nul 2>&1
if not errorlevel 1 set "GRUPO=Admins. del dominio"
set "ORDEN=net.exe group "%GRUPO%" /domain"
call :consulta "Administradores del dominio"

rem --- Resumen ----------------------------------------------------------------
:terminar
call :calcular_hash "%SALIDA%"
echo.
echo Consultas: %CONSULTAS%
echo Con error: %ERRORES%
echo Archivo:   "%SALIDA%"
echo SHA256:    %HASH%
echo.
echo Anote el SHA256 junto con quien autorizo la ejecucion.
goto :salir

:consulta
echo   - %~1
set /a CONSULTAS+=1 >nul
>>"%SALIDA%" echo.
>>"%SALIDA%" echo #### SECCION: %~1
>>"%SALIDA%" echo Comando: %ORDEN%
>>"%SALIDA%" echo Hora: %DATE% %TIME%
>>"%SALIDA%" 2>&1 <nul %SIS%\%ORDEN%
set "CODIGO=%ERRORLEVEL%"
if not "%CODIGO%"=="0" set /a ERRORES+=1 >nul
>>"%SALIDA%" echo.
>>"%SALIDA%" echo #### CODIGO: %CODIGO%
exit /b 0

:calcular_hash
set "HASH="
for /f "skip=1 delims=" %%H in ('%SIS%\certutil.exe -hashfile "%~1" SHA256 2^>nul') do if not defined HASH set "HASH=%%H"
if not defined HASH set "HASH=No disponible" & exit /b 0
set "HASH=%HASH: =%"
if "%HASH:~63,1%"=="" set "HASH=No disponible" & exit /b 0
if not "%HASH:~64,1%"=="" set "HASH=No disponible"
exit /b 0

:en_git
echo ERROR: la carpeta esta dentro de un repositorio de Git: "%REVISAR%"
echo Copie este archivo a otra carpeta, o indique una: %NOMBRE% "D:\Evidencias"
set "FIN=1"
goto :salir

:sin_carpeta
echo ERROR: no se puede escribir en la carpeta "%CARPETA%"
echo Indique otra: %NOMBRE% "D:\Evidencias"
set "FIN=1"
goto :salir

:ayuda
echo Uso: %NOMBRE% [carpeta] [/omitirdominio] [/sinpausa]
echo.
echo   carpeta          Donde guardar el resultado.
echo                    Por defecto, la misma carpeta de este archivo.
echo   /omitirdominio   No ejecuta las consultas al dominio.
echo   /sinpausa        No espera una tecla al terminar.
set "FIN=1"

:salir
if "%PAUSA%"=="Si" pause
endlocal & exit /b %FIN%
