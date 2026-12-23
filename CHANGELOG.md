# Registro de cambios

## Sin publicar

### Agregado

- `Test-SegregacionRed.ps1` 1.0.0: prueba qué puertos se ven entre redes internas.
- `Test-SegregacionRed.cmd`, `Test-PuertosSalida.cmd` y `Test-FiltradoWeb.cmd` 1.0.0: versiones para CMD, sin PowerShell.
- `ConvertTo-ResultadoExcel.ps1` 1.0.0: pasa a Excel los resultados de esas tres.
- `Get-InformacionEquipo.cmd` 1.0.0: versión para CMD, sin PowerShell.
- `Get-InformacionEquipo.ps1`: opción `-ConvertirTexto`, que pasa a Excel el resultado de la versión de CMD.
- `.gitattributes`, para que los scripts descargados conserven su hash.

### Cambiado

- Todos los scripts preguntan en una ventana dónde guardar el resultado. `-RutaSalida` ahora es opcional.
- Los resultados se guardan en Excel (.xlsx) en lugar de CSV o texto, con una hoja *Parámetros*. `ConvertTo-MarkdownDocumento.ps1` sigue generando Markdown.
- Suben a la versión 2.0.0:
  - `Get-UsuariosActivosConSupervisor.ps1`
  - `Get-InformacionEquipo.ps1`
  - `ConvertTo-MarkdownDocumento.ps1`
  - `Test-PuertosSalida.ps1`
  - `Test-FiltradoWeb.ps1`
  - `Get-ComparticionExterna.ps1`

## Primera carga: 2026-12-22

### Agregado

- Versión 1.0.0 de esos seis scripts.
