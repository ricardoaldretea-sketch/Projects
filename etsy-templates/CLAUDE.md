# Etsy Excel Templates — reglas del proyecto

Catálogo de plantillas de Excel (con y sin macros) para vender en línea. Claude construye
plantillas, guías, imágenes y textos de listings; Ricardo revisa, ajusta y publica cada producto.

## Plataforma de venta: Payhip (decisión de Ricardo, 1 dic 2026)

- Ricardo descartó Etsy: cobra cuota de apertura (MX$374) y US$0.20 por publicar. Quiere solo
  comisión por venta. Payhip plan Free Forever: 5 % por venta + PayPal/Stripe, sin cuota fija.
- Tienda: `payhip.com/GridwiseWorkbooks`, moneda USD, cobros por PayPal (conectado por Ricardo).
- Payhip no tiene API para crear productos: se suben desde el dashboard (Claude in Chrome con
  `file_upload`; el navegador integrado de Claude no puede subir archivos locales).
- Textos: `python src/payhip_listing.py` genera `listings/<slug>/payhip.json` (título corto,
  descripción HTML sin líneas de Etsy y sin `{{AI_DISCLOSURE}}`, por decisión de Ricardo).
- Todo producto se crea con visibilidad **Invisible**. Ricardo lo revisa y él lo cambia a Visible.
- Guía: `docs/payhip-setup.md`. La tienda de Etsy quedó sin abrir (sin pagar); el código de
  `etsy/` se conserva por si se retoma.

## Reglas del proyecto (obligatorias en todas las sesiones)

1. **Todo es original.** Nada se basa en archivos, formatos ni procesos del empleador de
   Ricardo (Honeywell) ni de terceros. Las plantillas de control de proyectos usan solo
   conceptos estándar públicos (EVM, CPM, Gantt, RAID), con diseño y código propios.
2. **Idioma del producto: inglés** (mercado principal de Etsy: EE. UU.). Las versiones en
   español son una fase opcional posterior.
3. **Dos formatos por plantilla:** `.xlsm` (con macros) y `.xlsx` (sin macros, con todo lo que
   funcione solo con fórmulas). La `.xlsx` es para Mac, Excel web o políticas que bloquean macros.
4. **Macros seguras y legibles.** Prohibido: acceso a red, borrar archivos fuera del libro,
   `Shell`, `Kill` sobre rutas externas, `CreateObject("WScript.*")`, APIs Win32 (`Declare`),
   modificar el registro (`SaveSetting`/`DeleteSetting` incluidos). Excepción permitida: exportar
   PDF con `ExportAsFixedFormat` a la carpeta que elija el usuario. El código VBA queda comentado
   y **sin contraseña** en el proyecto VBA.
5. **Política de IA de Etsy (actualizada en octubre de 2026): participación humana y transparencia.**
   - El script de Etsy **solo crea borradores**. Nunca publica ni cambia el estado a `active`.
   - Cada descripción incluye el marcador literal `{{AI_DISCLOSURE}}`; Ricardo escribe esa línea.
   - Las imágenes muestran el producto real (capturas del archivo real). Nada de mockups
     inventados ni imágenes generadas con IA.
6. **Secretos fuera del repo.** Llaves y tokens de Etsy en `.env` (o archivos de token locales),
   ignorados por git. Solo se versiona `.env.example` sin valores.
7. **Checkpoints.** Al terminar cada fase: detenerse, mostrar un resumen y esperar aprobación
   antes de seguir. En la Fase 3, checkpoint cada 5 plantillas.

## Pipeline técnico

- Libros base con `openpyxl` (formato, fórmulas, validaciones, gráficos).
- **VBA no se escribe con openpyxl.** Cada módulo vive como texto en `src/vba/<slug>/*.bas|*.cls`
  (ASCII, fin de línea CRLF; ver `.gitattributes`) y se inyecta con Excel real por COM
  (`pywin32`): `VBProject.VBComponents.Import` y `SaveAs(..., FileFormat=52)`.
- Requisito en Excel: Archivo → Opciones → Centro de confianza → Configuración del Centro de
  confianza → Configuración de macros → "Confiar en el acceso al modelo de objetos de proyectos de VBA".
- Helpers COM compartidos en `src/excel_com.py`. Sistema visual compartido en `src/style.py`.
- Las pruebas COM (`tests/`) solo corren en Windows con Excel; las pruebas de openpyxl corren en
  cualquier sistema.
- Compatibilidad objetivo: Excel 2016+. Si se usa `XLOOKUP`/`FILTER`/`LET`, documentarlo en la
  guía y en el listing.
- Cero errores `#REF!`, `#DIV/0!`, `#N/A` visibles, con datos de ejemplo y con el libro vacío.
- Etsy API (verificado dic 2026): header x-api-key = keystring:shared_secret; token en
  https://api.etsy.com/v3/public/oauth/token; redirect_uri https exacto; when_made=2020_2026;
  tags sin '&' (solo letras, números, espacios, - y ').
- Etsy Open API v3: confirmar endpoints y valores válidos en developers.etsy.com antes de
  programar; no asumir desde memoria. Límite: 5 archivos digitales de 20 MB por listing.

## Cómo construir y probar

```
python src/build.py              # .xlsx + guía PDF + README; en Windows con Excel también la .xlsm
python src/build.py --no-com     # sin Excel (Linux/Mac/nube)
python -m pytest tests -q        # test_templates (cualquier SO) + test_com (solo Windows+Excel)
python src/build_bundles.py      # ZIPs por bundle en dist/bundles/ (después de las .xlsm)
```

- Cada builder (`src/builders/<slug>.py`) expone `SPEC` (textos de Start Here y de la guía) y `build(ctx)`.
  Se ejecuta dos veces: `ctx.macro=True` (base de la .xlsm, botones en `build/<slug>/manifest.json`)
  y `ctx.macro=False` (la .xlsx final).
- Rangos con nombre: todo el VBA y las pruebas usan nombres, nunca direcciones fijas. Los nombres
  `smp_*` son los datos de ejemplo que borra "Clear Sample Data".
- Las macros llaman `SetTestMode True, <carpeta>` en pruebas: sin MsgBox ni diálogos.
- Estilo (pedido de Ricardo): claro y editorial. NADA de bandas oscuras con letra blanca. Títulos serif
  (Georgia), encabezados de tabla en piedra clara, paleta verde bosque + arena + carbón.
- Columnas auxiliares de ranking: ancho 0.6 con letra blanca, NO ocultas (LibreOffice no calcula
  columnas ocultas largas y la verificación falla).
- Revisión visual: renderizar con LibreOffice a PDF/PNG y revisar cada hoja antes de dar por buena
  una plantilla (estética profesional = requisito, no extra).

## Estructura

```
docs/          catalog.md, pricing.md, etsy-setup.md
src/style.py   sistema visual
src/builders/  un builder por plantilla
src/vba/       módulos VBA por plantilla
tests/         pruebas automatizadas
dist/          productos finales y bundles (no versionado)
listings/      imágenes + listing.json por producto
etsy/          OAuth PKCE y upload_drafts.py
scripts/       utilidades (p. ej. phase0_check.py)
```

## Estado de fases

- [x] CLAUDE.md
- [x] Fase 0: setup técnico (prueba "Hello" por COM pasa en Windows, 1 dic 2026)
- [x] Fase 1: investigación y catálogo (aprobado: 22 plantillas, precios en docs/pricing.md)
- [x] Fase 2: piloto (invoice-generator, monthly-budget, gantt-chart-planner) con .xlsm y tests COM
- [x] Fase 3: catálogo completo (22 plantillas en 4 nichos) + bundles ZIP. .xlsm generadas y tests COM
  verdes en Windows (1 dic 2026). Las macros mueven el cursor con `SafeSelect` (nunca `.Select`
  directo: falla con Excel oculto y trababa las pruebas)
- [x] Fase 4: assets para Etsy (imágenes reales vía LibreOffice + Gelasio, listing.json x27, overview.csv; ver docs/etsy-assets.md). Pendiente de Ricardo: revisión y línea {{AI_DISCLOSURE}}
- [~] Fase 5: Etsy descartado (ver arriba); código de etsy/ en pausa.
- [x] Fase 6: Payhip. Tienda creada, PayPal conectado, los 27 productos (22 plantillas + 5 bundles)
  subidos el 1 dic 2026 y Visibles desde el 4 dic 2026 (pedido de Ricardo); links en
  docs/payhip-setup.md.
- [~] Fase 7: promoción en Pinterest. 27 pines 1000x1500 con capturas reales y textos en
  listings/pinterest_pins.csv (`python src/pinterest_pins.py`, ver docs/pinterest.md). Cuenta Business y 5
  tableros creados; 5 pines publicados el 4 dic 2026, faltan 22 (ver docs/pinterest.md).
