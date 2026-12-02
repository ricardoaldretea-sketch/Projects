# Payhip: tienda y subida de productos

Plataforma elegida el 1 dic 2026 en lugar de Etsy (ver `CLAUDE.md`).

## Costos (verificado en payhip.com/pricing, dic 2026)

- Plan **Free Forever**: US$0 al mes, sin cuota de apertura, sin cobro por publicar.
- 5 % por venta + comisión de PayPal o Stripe (~2.9 % + US$0.30).
- Payhip no trae compradores por sí solo como Etsy: el tráfico se consigue fuera
  (Pinterest, redes, blog). Payhip tiene un Marketplace, pero es secundario.

## Lo que ya está hecho

- Cuenta creada por Ricardo. Tienda: `payhip.com/GridwiseWorkbooks`.
- Moneda predeterminada: USD. Descripción en estado de cuenta: `PAYHIP*GRIDWISE`.
- PayPal conectado (Ricardo). Stripe sin conectar (opcional).

## Generar los textos

```
python src/listing_json.py      # listing.json (base, también sirve para Etsy)
python src/payhip_listing.py    # listings/<slug>/payhip.json
```

`payhip.json` trae `title`, `price`, `description_html`, `images` (portadas, máx. 9) y
`files` (archivos que recibe el comprador). Visibilidad inicial: `invisible`.

## Subir un producto (Claude in Chrome)

1. Products > Add Product > Digital Product (`/product/add/digital`).
2. `file_upload` al input de "File(s)" con los archivos de `files`.
3. `file_upload` al input de "Cover" con las imágenes de `images`.
4. Título y precio con `form_input`.
5. Descripción: el editor es Quill. Pegar con
   `document.querySelector('.ql-editor').closest('.ql-container').__quill.clipboard.dangerouslyPasteHTML(html)`.
6. Visibility: **Invisible**. Botón "Add Product".
7. Ricardo revisa el producto y él cambia la visibilidad a Visible.

El navegador integrado de Claude no puede subir archivos locales; por eso se usa Chrome.
La carpeta del proyecto debe estar compartida con la sesión de Claude para `file_upload`.

## Productos subidos

| Producto | Link | Visibilidad |
|---|---|---|
| Invoice Generator | https://payhip.com/b/g8nOi | Invisible (en revisión) |
