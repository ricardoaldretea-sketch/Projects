# Instrucciones para Claude con control de pantalla (Etsy)

Copia todo lo que está debajo de la línea y pégalo en una conversación nueva de la app de
escritorio de Claude con **Computer use** activado.

---

Toma control de mi pantalla (computer use) y guíame para dejar lista mi tienda de Etsy y la app de
desarrollador. Es para vender plantillas de Excel como descargas digitales.

Reglas para ti:
- Detente y pásame el control cada vez que haya que escribir una contraseña, un código de
  verificación, datos de tarjeta o de banco, mi identificación o datos fiscales. Nunca los escribas
  tú ni los leas en voz alta.
- No publiques ningún listing ni pagues nada. Si algo pide un pago, detente y pregúntame.
- Antes de cada clic importante (crear, guardar, enviar), dime qué vas a hacer.
- Si Etsy muestra algo distinto a lo que describo aquí, dime qué ves y pregúntame antes de seguir.

## Paso 1. Abrir la tienda
1. Abre https://www.etsy.com/sell y haz clic en "Get started". Si pide iniciar sesión o crear
   cuenta, detente: lo hago yo.
2. Shop preferences: idioma English, país el mío (pregúntame), moneda US Dollar. Guarda.
3. Nombre de la tienda: pregúntame cuál quiero. Si está ocupado, propón 3 variantes sin marcas de
   terceros.
4. Si el asistente pide crear un primer listing para avanzar, guárdalo como borrador con datos
   mínimos (lo borraré después). No lo publiques.
5. "How you'll get paid", identidad y "Billing": detente y dame el control. Lo lleno yo.
6. Activa la verificación en dos pasos en Account settings > Security (si pide códigos, dame el
   control).

## Paso 2. Políticas de la tienda
En Shop Manager > Settings > Policies (o "Shop policies"):
1. Returns and exchanges: no acepto devoluciones ni cambios en descargas digitales. Agrega el
   texto: "Digital items can't be returned, but if a file doesn't work for you, message me and
   I'll help."
2. Privacy policy: usa la plantilla de Etsy.
3. Si hay sección de FAQ, agrega estas tres:
   - "Will I receive a physical item?" → "No. This is an instant digital download."
   - "Does it work on Mac?" → "Yes, use the .xlsx version (no macros). The .xlsm version with
     buttons is for Excel for Windows."
   - "The buttons don't work." → "On Windows, right-click the file > Properties > Unblock, then
     open it and click Enable Content. The User Guide shows each step."
4. Guarda y muéstrame cómo quedó.

## Paso 3. Registrar la app de desarrollador
1. Abre https://www.etsy.com/developers/register
2. Llena:
   - Name: Template Drafts Uploader
   - Description: Personal tool to upload my own digital listings as drafts.
   - Who will be the users of this application: Just myself (my own shop).
   - Is your application commercial: No.
   - Acepta los términos solo después de mostrármelos.
3. Crea la app y abre "Your Apps" (https://www.etsy.com/developers/your-apps).
4. En la configuración de la app, en Callback URLs, registra exactamente:
   https://localhost:3003/callback
   (sin barra al final). Guarda.
5. Muéstrame dónde están la Keystring y el Shared secret, pero NO los copies a ningún lado ni los
   escribas: yo los pongo en mi archivo .env.

## Paso 4. Termina
Hazme un resumen: nombre de la tienda, qué quedó listo y qué falta que haga yo.
