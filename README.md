# auditoria-ti-toolkit

Scripts de PowerShell para recopilar información en auditorías de TI y de ISO/IEC 27001:2022. No modifican los sistemas auditados: solo escriben el archivo de resultados.

## Scripts

| Script | Qué obtiene | Controles relacionados |
|---|---|---|
| [ActiveDirectory/Get-UsuariosActivosConSupervisor.ps1](ActiveDirectory/Get-UsuariosActivosConSupervisor.ps1) | Usuarios activos y su supervisor | A.5.16, A.5.18 |
| [Microsoft365/Get-ComparticionExterna.ps1](Microsoft365/Get-ComparticionExterna.ps1) | Contenido compartido con externos en SharePoint y OneDrive | A.5.14, A.8.3 |
| [Red/Test-FiltradoWeb.ps1](Red/Test-FiltradoWeb.ps1) | Categorías de sitios que el filtro web permite | A.8.23 |
| [Red/Test-PuertosSalida.ps1](Red/Test-PuertosSalida.ps1) | Puertos TCP permitidos hacia Internet | A.8.20 |
| [Windows/Get-InformacionEquipo.ps1](Windows/Get-InformacionEquipo.ps1) | Equipo, administradores locales y dominio | A.5.18, A.8.2, A.8.9 |
| [Windows/ConvertTo-MarkdownDocumento.ps1](Windows/ConvertTo-MarkdownDocumento.ps1) | Utilidad: convierte documentos a Markdown | No aplica |

## Uso

Requieren Windows PowerShell 5.1. Cada script incluye su ayuda, con permisos, parámetros y ejemplos:

```powershell
Get-Help .\Red\Test-PuertosSalida.ps1 -Full
```

## Antes de ejecutarlos

- Obtenga autorización documentada del responsable del sistema.
- Guarde los resultados fuera de este repositorio. Pueden contener datos personales o confidenciales.
- Registre el script, su versión y hash, el equipo, la fecha y quién autorizó.
- No evada los controles del equipo. Si uno impide la ejecución, solicite una vía autorizada.

Los resultados apoyan el criterio del auditor; no demuestran por sí solos el cumplimiento de un control.

Los cambios de cada versión están en [CHANGELOG.md](CHANGELOG.md).
