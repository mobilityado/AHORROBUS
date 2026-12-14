# AHORROBUS · Ejecutivo V3
## Identidad visual
Se incorporó el logotipo compartido y una paleta azul corporativo, dorado y gris.

## Funciones
- Selector de usuarios activos de la hoja USUARIOS.
- Selección múltiple de Excel o ZIP en un único explorador.
- Identificación de cinco reportes y validaciones de estructura y periodo.
- Comprobaciones diarias ADS contra sus detalles.
- Descarga de informe ejecutivo XLSX con portada/resumen, matriz de validaciones y hojas fuente con encabezados, filtros y formatos.
- Diseño adaptable a móvil y escritorio.

## Instalación
1. Mantén el Google Sheet existente.
2. Actualiza `Code.gs` en Apps Script usando la versión anterior ya configurada; no cambies la estructura de la pestaña USUARIOS.
3. Implementa una nueva versión de la aplicación web y copia la URL `/exec`.
4. Sustituye `PEGA_AQUI_LA_URL_NUEVA_DE_TU_APPS_SCRIPT` en `app.js`.
5. Publica todos los archivos de esta carpeta en GitHub Pages.

## Alcance contable importante
El libro descargable incluye el resumen ejecutivo y todas las hojas fuente. La conciliación global JDE vs ADS vs CIA queda identificada expresamente como pendiente de liberación. El Excel modelo incorpora saldos históricos, ajustes, compensaciones, asignación de centros de pago y cruces por lote; no se deben inferir ni declarar conciliados con simples totales diarios. Para completar el motor definitivo se deben formalizar esas reglas y reproducir las hojas RECARGAS, DIFERENCIAS RECARGAS, REDENCION CIA, REDENCION TAQUILLA, DIFERENCIAS RED TAQUILLA, Información, Análisis y Resumen.

La descarga no debe utilizarse como documento contable final hasta validar sus importes contra el Excel modelo autorizado.
