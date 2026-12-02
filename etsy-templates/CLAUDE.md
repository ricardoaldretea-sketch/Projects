# Etsy Excel Templates — reglas del proyecto

Catálogo de plantillas de Excel (con y sin macros) para vender en Etsy. Claude construye
plantillas, guías, imágenes, textos de listings y el script de borradores; Ricardo revisa,
ajusta y publica cada listing manualmente.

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
- Etsy Open API v3: confirmar endpoints y valores válidos en developers.etsy.com antes de
  programar; no asumir desde memoria. Límite: 5 archivos digitales de 20 MB por listing.

## Cómo construir y probar

```
python src/build.py              # .xlsx + guía PDF + README; en Windows con Excel también la .xlsm
python src/build.py --no-com     # sin Excel (Linux/Mac/nube)
python -m pytest tests -q        # test_templates (cualquier SO) + test_com (solo Windows+Excel)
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
- [ ] Fase 0: setup técnico (prueba "Hello" por COM pendiente en Windows)
- [x] Fase 1: investigación y catálogo (aprobado: 22 plantillas, precios en docs/pricing.md)
- [ ] Fase 2: piloto (invoice-generator, monthly-budget, gantt-chart-planner) construido y aprobado; falta correr COM/.xlsm en Windows
- [ ] Fase 3: escalar catálogo. Lote 1 (Project Control #2-#6: evm-tracker, raid-log, project-budget-tracker, resource-capacity-planner, milestone-tracker) construido. Lote 2 (Small Business #8-#12: quote-builder, inventory-tracker, crm-pipeline, mileage-log, income-expense-tracker) construido; Lote 3 (Personal Finance #14-#18: debt-payoff-planner, savings-goals-tracker, expense-tracker, net-worth-tracker, bill-subscription-tracker) construido; faltan Freelancers (#19-#22)
- [ ] Fase 4: assets para Etsy
- [ ] Fase 5: integración con Etsy (solo borradores)
