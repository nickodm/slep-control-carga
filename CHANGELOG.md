# Changelog

El formato se basa en [Keep a Changelog](https://keepachangelog.com/es-ES/1.1.0/).

## [0.2.0] - 2026-12-28

### Añadido

- Hoja **Agua** en el archivo que genera `read`, con las unidades con menos de 12 meses reportados y su consumo (m3).
- Unidades pendientes de agua en el resumen en consola.

### Cambiado

- La hoja `Resumen` del archivo generado ahora se llama **Energía**.
- Los meses reportados de energía se cuentan a partir de las columnas mensuales del reporte, en vez de leer la columna de total.
- El código se reorganizó en `control_carga.core`; `reader.py` se reemplazó por `reports.py`.

## [0.1.0] - 2026-12-24

Primera versión.

### Añadido

- Comando `download` para descargar el reporte de control de carga del día.
- Comando `read` para generar un archivo `.xlsx` con las unidades pendientes de energía, o listar las unidades con `--units`.
- Archivo de configuración con la carpeta de descargas.

[0.2.0]: https://github.com/nickodm/slep-control-carga/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/nickodm/slep-control-carga/releases/tag/v0.1.0
