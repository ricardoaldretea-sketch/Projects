# Pinterest: pines para promocionar la tienda de Payhip

Decisión de Ricardo (4 dic 2026): promocionar con Pinterest. Es gratis y funciona como buscador:
un pin bien titulado sigue trayendo visitas durante meses.

## Generar los pines

```
python src/pinterest_pins.py            # los 27 pines + listings/pinterest_pins.csv
python src/pinterest_pins.py raid-log   # solo uno (no reescribe el CSV)
```

- Salida: `listings/<slug>/pinterest/pin-1.jpg`, 1000x1500 (2:3, formato recomendado por Pinterest).
- La captura sale de `listings/<slug>/images/02.jpg` (captura real del libro, regla 5: nada de
  mockups ni imágenes con IA). Si la hoja es ancha, se usa su parte izquierda para que se lea.
  Excepciones: Gantt se muestra completo (las barras son lo importante) y Resource Capacity usa
  `03.jpg` (su 02 tiene muchas filas vacías).
- Bundles: las dos primeras columnas de la cuadrícula de miniaturas.
- Fuentes: Georgia/Arial en Windows, Gelasio/Liberation en Linux. No usa `fc-match`.

## Textos (`listings/pinterest_pins.csv`)

Columnas: `slug, title, description, board, link, image`.

- `title`: título con palabras clave del listing, cortado en una coma para no pasar de 100 caracteres.
- `description`: nombre, beneficios, formatos y 5 hashtags; máx. 500 caracteres.
- `link`: la página del producto en Payhip (`https://payhip.com/b/<código>`).
- `board`, cinco tableros:
  - Project Management Templates
  - Small Business Spreadsheets
  - Budget and Personal Finance Spreadsheets
  - Freelancer Tools and Templates
  - Excel Template Bundles

## Cuenta y estado (4 dic 2026)

- Cuenta **Pinterest Business "Gridwise Workbooks"**, ligada a la cuenta personal de Ricardo
  (él la abrió; Claude llenó el cuestionario: comerciante en línea, sitio
  `https://payhip.com/GridwiseWorkbooks`, objetivo "aumentar ventas en línea", sin anuncios).
- Los cinco tableros ya existen (públicos).
- Publicados el 4 dic 2026, uno por tablero: Invoice Generator, Gantt Chart Project Planner,
  Monthly Budget with Rollover, Freelance Time Tracker and Invoicer, Everything Bundle.
- Pendientes: los otros 22 pines del CSV, unos 3 a 5 por día (práctica común entre creadores,
  no una regla publicada por Pinterest). El Pin builder tiene "Publicar más adelante" para
  programarlos.

## Subir un pin (Claude in Chrome)

1. `mx.pinterest.com/pin-creation-tool/`, `find "file input Carga de archivos"` y `file_upload`
   con `pin-1.jpg` (el ref cambia después de cada publicación).
2. Clic y escribir en Título, Descripción y Enlace (valores del CSV).
3. Tablero: elegirlo de la lista ("Crear tablero" si no existe).
4. "Temas etiquetados": se dejan vacíos (las sugerencias salen en español y no aplican).
5. "Marcar como Modificado por IA": apagado; la imagen es una captura real compuesta por código.
6. "Publicar" y cerrar con Escape el aviso de la extensión de Pinterest.
7. La carga masiva por CSV de Pinterest pide la imagen en una URL pública, así que no se usa.

Siguiente idea: un segundo pin por producto (desde `03.jpg`) con otro título, para tener pines
nuevos cada semana sin repetir la imagen.
