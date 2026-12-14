# Control de Entregas de Vehículos

Aplicación web para registrar entregas, devoluciones y salidas a mantenimiento de vehículos:
checklist de inspección (incluye limpieza), diagrama de daños, fotos de evidencia, firmas,
reporte PDF por registro y exportación a Excel.

- **Aplicación:** https://alvaradoreyes431-hub.github.io/control-vehiculos/
- `index.html`: la aplicación completa (un solo archivo, funciona sin internet).
- `google-apps-script.gs`: código para Google Apps Script que guarda los registros en Google Sheets
  y las fotos/firmas en Google Drive.

## Cómo funciona el guardado
Cada teléfono guarda sus registros en el navegador. Si está configurado el enlace de Apps Script,
los registros se suben a la hoja de Google y el historial muestra también los de todo el equipo.
Sin internet, quedan como "Pendiente" y se suben solos al volver la conexión.
