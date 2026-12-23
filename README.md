# auditoria-ti-toolkit

Scripts de PowerShell para recopilar información en auditorías de TI y de ISO/IEC 27001:2022. No modifican los sistemas auditados: solo escriben el archivo de resultados.

## Scripts

| Script | Qué obtiene | Controles relacionados |
|---|---|---|
| [ActiveDirectory/Get-UsuariosActivosConSupervisor.ps1](ActiveDirectory/Get-UsuariosActivosConSupervisor.ps1) | Usuarios activos y su supervisor | A.5.16, A.5.18 |
| [Microsoft365/Get-ComparticionExterna.ps1](Microsoft365/Get-ComparticionExterna.ps1) | Contenido compartido con externos en SharePoint y OneDrive | A.5.14, A.8.3 |
| [Red/Test-FiltradoWeb.ps1](Red/Test-FiltradoWeb.ps1) | Categorías de sitios que el filtro web permite | A.8.23 |
| [Red/Test-PuertosSalida.ps1](Red/Test-PuertosSalida.ps1) | Puertos TCP permitidos hacia Internet | A.8.20 |
| [Red/Test-SegregacionRed.ps1](Red/Test-SegregacionRed.ps1) | Puertos de otras redes internas que se ven desde el equipo | A.8.20, A.8.22 |
| [Red/Test-FiltradoWeb.cmd](Red/Test-FiltradoWeb.cmd) | Filtrado web desde CMD, sin PowerShell | A.8.23 |
| [Red/Test-PuertosSalida.cmd](Red/Test-PuertosSalida.cmd) | Puertos hacia Internet desde CMD, sin PowerShell | A.8.20 |
| [Red/Test-SegregacionRed.cmd](Red/Test-SegregacionRed.cmd) | Puertos entre redes internas desde CMD, sin PowerShell | A.8.20, A.8.22 |
| [Red/ConvertTo-ResultadoExcel.ps1](Red/ConvertTo-ResultadoExcel.ps1) | Utilidad: pasa a Excel los resultados de las pruebas de red en CMD | No aplica |
| [Windows/Get-InformacionEquipo.ps1](Windows/Get-InformacionEquipo.ps1) | Equipo, administradores locales y dominio | A.5.18, A.8.2, A.8.9 |
| [Windows/Get-InformacionEquipo.cmd](Windows/Get-InformacionEquipo.cmd) | Lo mismo desde CMD, sin PowerShell; guarda texto | A.5.18, A.8.2, A.8.9 |
| [Windows/ConvertTo-MarkdownDocumento.ps1](Windows/ConvertTo-MarkdownDocumento.ps1) | Utilidad: convierte documentos a Markdown | No aplica |

## Uso

Requieren Windows PowerShell 5.1. Al iniciar, preguntan en una ventana dónde guardar el resultado, que se genera en Excel (.xlsx) sin necesidad de tener Excel instalado. `ConvertTo-MarkdownDocumento.ps1` genera Markdown.

En un servidor sin interfaz gráfica, use el parámetro `-RutaSalida`. Cada script incluye su ayuda, con permisos, parámetros y ejemplos:

```powershell
Get-Help .\Red\Test-PuertosSalida.ps1 -Full
```

### Equipos donde no se permite PowerShell

Hay versiones para CMD de la información del equipo y de las pruebas de red. Úselas solo si la autorización lo incluye. Las de red necesitan `curl.exe`, que viene con Windows 10, Windows 11 y Windows Server 2019 o posterior.

Copie el `.cmd` a una carpeta fuera de este repositorio; ahí mismo guarda el resultado, como texto:

```bat
Get-InformacionEquipo.cmd
Test-PuertosSalida.cmd
Test-FiltradoWeb.cmd /texto "Web Page Blocked"
Test-SegregacionRed.cmd /origen "Red de usuarios" /destino "192.168.10.0/24"
```

Con `/?` cada prueba de red muestra sus opciones. Luego, en el equipo del auditor, convierta el texto a Excel:

```powershell
.\Windows\Get-InformacionEquipo.ps1 -ConvertirTexto
.\Red\ConvertTo-ResultadoExcel.ps1
```

## Antes de ejecutarlos

- Obtenga autorización documentada del responsable del sistema.
- Guarde los resultados fuera de este repositorio. Pueden contener datos personales o confidenciales.
- Registre quién autorizó la ejecución. La hoja *Parámetros* de cada libro ya incluye el script, su versión y hash, el equipo y la fecha.
- Avise al equipo de seguridad antes de las pruebas de red: un IDS o EDR puede detectarlas.
- No evada los controles del equipo. Si uno impide la ejecución, solicite una vía autorizada.

Los resultados apoyan el criterio del auditor; no demuestran por sí solos el cumplimiento de un control.

Los cambios de cada versión están en [CHANGELOG.md](CHANGELOG.md).
