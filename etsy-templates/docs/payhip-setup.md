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

Atajo usado el 1 dic 2026 para subir el catálogo: en cada producto, un solo `browser_batch`
con navigate → `find "file-input"` (los refs salen siempre `ref_81` archivos y `ref_106`
portadas) → dos `file_upload` → JS que llena título, precio, descripción e Invisible, espera a
que suban todos los archivos e imágenes y solo entonces pulsa "Add Product". Antes de navegar
al siguiente, esperar a que la URL sea `/product/addit` ("was added successfully"); si se
navega antes, el envío se pierde.

## Productos subidos (27, subidos Invisible el 1 dic 2026, Visibles desde el 4 dic 2026)

Del 1 al 4 dic: 0 visitas y 0 ventas (estaban ocultos). El 4 dic Ricardo pidió ponerlos
Visibles; la tienda pública `payhip.com/GridwiseWorkbooks` ya los muestra.
Sección "About Me" de la tienda (Store > Store Builder > About Me): título "About Gridwise
Workbooks", texto propio en inglés y sin la foto de ejemplo de Payhip (4 dic 2026).
Promoción: pines de Pinterest listos (ver `docs/pinterest.md`); falta la cuenta de Pinterest.

| Producto | Precio (USD) | Link |
|---|---|---|
| Invoice Generator | 5.99 | https://payhip.com/b/g8nOi |
| Bill and Subscription Tracker | 3.99 | https://payhip.com/b/DPHiC |
| Client and Project Tracker | 4.99 | https://payhip.com/b/7Eseb |
| Simple CRM and Sales Pipeline | 5.99 | https://payhip.com/b/rByAo |
| Debt Payoff Planner | 3.99 | https://payhip.com/b/dMS5T |
| Earned Value Tracker | 6.99 | https://payhip.com/b/g2lHo |
| Expense Tracker | 3.99 | https://payhip.com/b/wP0cn |
| Freelance Rate and Quote Calculator | 3.99 | https://payhip.com/b/sgZ9D |
| Freelance Income and Tax Set-Aside | 4.99 | https://payhip.com/b/BrvE6 |
| Freelance Time Tracker and Invoicer | 6.99 | https://payhip.com/b/nTre2 |
| Gantt Chart Project Planner | 6.99 | https://payhip.com/b/9gQRo |
| Income and Expense Tracker | 5.99 | https://payhip.com/b/z8Ljn |
| Inventory Tracker | 5.99 | https://payhip.com/b/0hAMF |
| Mileage Log | 3.99 | https://payhip.com/b/vcnO6 |
| Milestone and Deliverables Tracker | 4.99 | https://payhip.com/b/jqBni |
| Monthly Budget with Rollover | 4.99 | https://payhip.com/b/oiyzc |
| Net Worth Tracker | 3.99 | https://payhip.com/b/3g20A |
| Project Budget vs Actual | 5.99 | https://payhip.com/b/iWNV9 |
| Quote and Estimate Builder | 4.99 | https://payhip.com/b/IKXoO |
| RAID Log | 4.99 | https://payhip.com/b/r60EM |
| Resource Capacity Planner | 5.99 | https://payhip.com/b/UZKg4 |
| Savings Goals Tracker | 3.99 | https://payhip.com/b/zghle |
| Freelancer Kit (bundle) | 12.99 | https://payhip.com/b/51JxG |
| Personal Finance Kit (bundle) | 12.99 | https://payhip.com/b/Lh9Dl |
| Project Control Toolkit (bundle) | 19.99 | https://payhip.com/b/LWrZs |
| Small Business Toolkit (bundle) | 17.99 | https://payhip.com/b/wPXRt |
| Everything Bundle | 34.99 | https://payhip.com/b/JFd9S |
