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

## Publicar (pendiente)

1. Ricardo crea una cuenta **Pinterest Business** gratis (él pone correo, contraseña y códigos)
   No hace falta reclamar sitio: `payhip.com` no es de Ricardo.
2. Crear los cinco tableros.
3. Subir los pines con el Pin builder (Claude in Chrome con `file_upload`), pegando título,
   descripción, link y tablero del CSV. Conviene repartirlos, unos 3 a 5 por día (práctica común
   entre creadores, no una regla publicada por Pinterest).
4. La carga masiva por CSV de Pinterest pide la imagen en una URL pública, así que aquí no se usa.

Siguiente idea: un segundo pin por producto (desde `03.jpg`) con otro título, para tener pines
nuevos cada semana sin repetir la imagen.
