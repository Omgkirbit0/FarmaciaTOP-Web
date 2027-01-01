# Farmacia TOP

Sitio web de Farmacia TOP — Cl. 9 #84A-08, Belén, Medellín.

- En línea: https://farmaciatop.omgthekirby.workers.dev (Cloudflare publica solo cada cambio en `main`).
- Todo el sitio está en `index.html`.
- WhatsApp y horario se cambian al final del archivo, en la sección `CONFIGURACIÓN`.
- Para agregar una novedad, copia un bloque `<div class="tarjeta">` dentro de la sección `novedades`.

## Tienda

- `tienda.html` muestra `datos/productos.json`; el pedido se envía por WhatsApp.
- Actualizar productos: `python3 herramientas/importar_productos.py INFORME.xlsx` y publicar el cambio de `datos/productos.json`.
- Fotos: `img/productos/CODIGO.jpg` (también .png o .webp) y volver a importar.
- Medicamentos de venta libre: sus códigos van en `herramientas/venta_libre.txt`. Los demás salen como "requiere fórmula" y solo al buscarlos.
- **No subir informes de ORION**: el repositorio es público.
- Al abrir la tienda: importar productos reales y quitar la línea `noindex` de `tienda.html`.
- Textos legales: `legal.html`. El pie de página se repite en `index.html`, `tienda.html` y `legal.html`; si cambias uno, cambia los tres.
- Antes de publicar: completar lo resaltado en `legal.html` y quitar su aviso de borrador y su `noindex`.
