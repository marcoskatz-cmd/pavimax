# PAVIMAX — Panel

Panel web para que el operario vea pedidos pendientes de PAVIMAX (asfalto en frío embolsado), los marque como entregados (con foto del remito) y registre la producción diaria. Lleva el control de stock automático.

- **App pública**: https://marcoskatz-cmd.github.io/pavimax/
- **Backend**: Google Sheets + Apps Script
- **Fotos**: Google Drive

## Estructura

- `index.html` — la web (frontend completo, sin build)
- `Code.gs` — backend de Apps Script (pegar en script.google.com)
- `appsscript.json` — manifiesto del Apps Script
- `SETUP.md` — pasos para configurar desde cero

## Cómo se actualiza el panel

Editar `index.html` → `git add . && git commit -m "..." && git push origin main`. GitHub Pages redeploya solo en 1-3 min.

## Cómo se actualiza el backend

Editar `Code.gs` localmente → copiarlo al editor de Apps Script en Google → **Implementar → Administrar implementaciones → editar → Versión nueva → Implementar**. La URL no cambia.

## Si un pedido "desaparece" (no está en pendientes ni en entregados)

Hasta nov-2026 las tandas se escribían en un orden fijo de columnas; como la columna `granel_tn` quedó al final de la hoja **ENTREGAS_PARCIALES**, los pedidos nuevos se guardaban corridos una columna y el panel no los mostraba. El backend ya escribe según el encabezado real de la hoja. Para arreglar las filas que quedaron corridas, una vez (es idempotente, se puede repetir sin riesgo):

- en el editor de Apps Script, ejecutar la función `repararTandasCorridas`, o
- abrir en el navegador `URL_DEL_WEB_APP?action=reparar` (devuelve cuántas filas arregló).

También agrega la fila `granel_tn` en la hoja PRODUCTO si falta (para poder cargarle costo y precio).

## Desde el 28-nov-2026: corre sobre la plataforma nueva

El backend ya no es este Apps Script: las dos apps llaman a `https://ingeco-plataforma.vercel.app/api/pavimax`
(repo `ingeco-plataforma`, carpeta `sistemas/pavimax`). `Code.gs` quedó como **reenvío + ayudante de Drive**: la
dirección vieja `/exec` le pasa todo a la plataforma, y la plataforma le pide a este script que guarde las fotos de
remitos y las facturas en la carpeta de Drive de siempre.

- **No volver a subir el backend viejo con clasp.** Está guardado en `anterior/` (versión 31).
- Los cambios de lógica se hacen en `ingeco-plataforma/sistemas/pavimax/Code.gs`.
- La planilla de Google se actualiza sola cada 5 minutos y **se puede seguir editando a mano** (stock inicial,
  umbrales, costos y precios, usuarios, clientes, correcciones): lo escrito a mano viaja a la plataforma en la
  pasada siguiente. Si justo el sistema estaba escribiendo la misma pestaña y el cambio a mano agrega o borra
  filas, gana el sistema y hay que repetir el cambio.
- El recordatorio de las 17 h corre en la plataforma; `recordatorioProduccion()` quedó vacía acá a propósito.
- Volver atrás: `clasp deploy -i AKfycbwVT-G9YOvStVO12fwGfYLGfyag92uOssxx5YmfTN7WIbt1D7WacuLra-7zSI9Phzl2_g -V 31`
  y reponer la URL `/exec` en `cargar.html` e `index.html` (`API_URL`).
