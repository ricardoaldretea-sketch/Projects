# Configuración de Etsy (Fase 5): lo que haces tú

El script **solo crea borradores**. Nunca publica ni activa listings: tú revisas cada borrador,
escribes la línea de transparencia sobre IA y publicas a mano desde Etsy.

Todo esto se hace en tu PC (con internet normal). Tiempo estimado: 45-90 minutos, más lo que tarde
Etsy en verificar tu identidad.

---

## 1. Cuenta y tienda (manual, no se automatiza)

1. Entra a **etsy.com/sell** con la cuenta que usarás como vendedor y elige **Abrir tu tienda**.
2. Preferencias: idioma **inglés**, país y moneda **USD** (los precios del catálogo están en USD).
3. Nombre de la tienda: corto y fácil de recordar; revisa que no use marcas de terceros.
4. Crea un listing cualquiera si el asistente lo exige para terminar el alta (puedes borrarlo
   después) o guárdalo como borrador.
5. **Cómo te pagan:** datos bancarios y verificación de identidad (Etsy puede pedir identificación
   oficial y datos fiscales). Esto lo validas tú directamente con Etsy.
6. **Facturación:** tarjeta para las comisiones (listing de $0.20, etc.; ver `docs/pricing.md`).
7. Activa la **verificación en dos pasos** de la cuenta.

## 2. Políticas de la tienda

En **Shop Manager > Settings > Policies**:

- **Devoluciones y cambios:** para descargas digitales lo habitual es *no aceptar devoluciones*,
  porque el archivo no se puede "devolver". Explica que con gusto ayudas si el archivo tiene un
  problema.
- **Privacidad:** usa la plantilla de Etsy.
- **FAQ sugeridas:** "¿Recibo un producto físico?" (no, descarga inmediata), "¿Funciona en Mac?"
  (sí, la versión .xlsx), "¿Qué hago si no funcionan los botones?" (Unblock + Enable Content; ver
  la guía PDF).
- **Envío:** no aplica a descargas digitales.

## 3. Registrar la app en el portal de desarrolladores

1. Ve a **https://www.etsy.com/developers/register** (con tu cuenta de vendedor).
2. Llena el formulario:
   - *Name:* por ejemplo `Template Drafts Uploader`.
   - *Description:* "Personal tool to upload my own digital listings as drafts."
   - *Who will be the users of this application?* **Just myself / my own shop.**
   - *Is your application commercial?* **No.**
3. Al crearla, en **Your Apps** verás la **Keystring** y el **Shared secret**.
4. En la configuración de la app, en *Callback URLs*, registra exactamente:
   `https://localhost:3003/callback`
   (sin barra al final; Etsy exige `https://` y compara la URL letra por letra).
5. Las apps nuevas suelen empezar con acceso "personal": basta para tu propia tienda.

## 4. Llaves en `.env` (nunca en el repo)

En la carpeta `etsy-templates`:

```
copy .env.example .env
```

Abre `.env` y pega:

```
ETSY_KEYSTRING=<tu keystring>
ETSY_SHARED_SECRET=<tu shared secret>
ETSY_REDIRECT_URI=https://localhost:3003/callback
```

`.env` y `etsy/.tokens.json` están en `.gitignore`. No los compartas ni los subas a GitHub.

## 5. Autorizar el script (una vez)

```
pip install -r requirements.txt
python etsy/auth.py
```

1. Se abre Etsy pidiendo permiso para *ver y editar listings* y *ver tu tienda*. Acepta.
2. Etsy te manda a `https://localhost:3003/callback?code=...`. **Es normal que la página no cargue.**
   Copia la dirección completa de la barra del navegador y pégala en la terminal.
3. El script valida la seguridad (state + PKCE), guarda el token y te muestra tu `shop_id`.
   Agrégalo a `.env`: `ETSY_SHOP_ID=...`

El token dura 1 hora y se renueva solo (el de renovación dura 90 días). Para revocar el acceso:
Etsy > Account settings > Apps you've connected.

## 6. Categoría (taxonomy)

```
python etsy/taxonomy.py
python etsy/taxonomy.py template
```

Elige la categoría que mejor describa plantillas digitales de hoja de cálculo y pon su número en
`.env` como `ETSY_TAXONOMY_ID=...`. (Si un producto necesita otra categoría, se puede poner
`taxonomy_id` en su `listing.json`.)

## 7. Línea de transparencia sobre IA

Tienes dos opciones:

- **Una sola línea para todos:** escríbela en `etsy/ai_disclosure.txt`. El script la pone en lugar
  de `{{AI_DISCLOSURE}}` en cada descripción.
- **Por listing:** deja el archivo sin crear; los borradores conservan el marcador
  `{{AI_DISCLOSURE}}` y lo reemplazas a mano en Etsy antes de publicar.

## 8. Generar las .xlsm y subir borradores

```
python scripts/phase0_check.py
python src/build.py
python -m pytest tests -v
python src/build_bundles.py
python src/listing_json.py
```

Luego, en este orden:

```
python etsy/upload_drafts.py --dry-run
python etsy/upload_drafts.py --only invoice-generator
```

**Detente aquí.** Revisa ese borrador en Etsy (Shop Manager > Listings > Drafts): fotos, archivos,
título, tags, precio, categoría y descripción. Si todo está bien:

```
python etsy/upload_drafts.py
```

El script guarda el avance en `listings/<slug>/etsy.json`: si se corta, vuelve a correrlo y
continúa donde se quedó sin duplicar borradores. Para volver a crear un borrador desde cero,
borra ese `etsy.json` (y el borrador en Etsy).

## 9. Antes de publicar cada borrador

- [ ] La línea de transparencia sobre IA está escrita.
- [ ] Las fotos se ven bien y la portada es la primera.
- [ ] Los 4 archivos (o el ZIP del bundle) están adjuntos.
- [ ] Precio, categoría, título y tags correctos.
- [ ] La descripción no tiene `{{AI_DISCLOSURE}}`.
- [ ] Publicas tú, desde Etsy.
