# Cómo poner el bot de Guille y Laly en funcionamiento

## Paso 0: Crear el bot en Telegram
Con BotFather, `/newbot`, elegí nombre y username (ej. `GastosPadresBot`).
Guardá el token que te da.

## Paso 1: subir el Excel a Dropbox
Subí `Gastos_Padres.xlsx` a la carpeta de la app en la cuenta de Dropbox de tu papá
(algo como `/Apps/GastosPadresBot/`). Tiene que llamarse exactamente igual.

## Paso 2: Dropbox
1. dropbox.com/developers/apps → Create app → Scoped access → App folder
2. Nombre: `GastosPadresBot`
3. Pestaña Permissions: activar `files.metadata.write`, `files.metadata.read`,
   `files.content.write`, `files.content.read` → Submit
4. Pestaña Settings: anotar App key y App secret (mostrar con "Show")

## Paso 3: generar el refresh token (con TU PAPÁ logueado en su cuenta)
1. Con Guillermo logueado en su Dropbox en el navegador, entrar a:
   `https://www.dropbox.com/oauth2/authorize?client_id=APP_KEY&token_access_type=offline&response_type=code`
2. Autorizar, copiar el código que aparece
3. En la Terminal:
```bash
curl https://api.dropbox.com/oauth2/token \
  -d code=EL_CODIGO \
  -d grant_type=authorization_code \
  -d client_id=APP_KEY \
  -d client_secret=APP_SECRET
```
4. Guardar el valor de `refresh_token` de la respuesta

## Paso 4: subir el código a GitHub
Repo nuevo (privado o público, no importa porque no hay secretos en el código),
subir `bot.py` y `requirements.txt`.

## Paso 5: crear el servicio en Render
- New + → Web Service → conectar el repo
- Runtime: Python 3 · Build: `pip install -r requirements.txt` · Start: `python bot.py`
- Plan: Free
- Environment Variables:

| Variable | Valor |
|---|---|
| `TELEGRAM_TOKEN` | el de BotFather |
| `DROPBOX_REFRESH_TOKEN` | el generado en el Paso 3 |
| `DROPBOX_APP_KEY` | App key |
| `DROPBOX_APP_SECRET` | App secret |
| `EXCEL_PATH` | `/Gastos_Padres.xlsx` |
| `USERS_PATH` | `/usuarios.json` |
| `WEBHOOK_URL` | la URL que te da Render (ej. `https://gastospadresbot.onrender.com`) |

- Create Web Service

## Comandos del bot
- Mensaje normal (ej. "5000 super efectivo") → carga el gasto directo
- Si el medio es "crédito" → el bot pregunta tarjeta, banco, cuotas y mes de inicio,
  y reparte el monto entre esa cantidad de meses
- "Ingresé 500000 sueldo" → carga un ingreso
- `/total` → resumen de todos los rubros del mes actual
- `/totalsuper` (o cualquier rubro pegado sin espacio) → total de ese rubro solo
- `/reset` → para volver a elegir quién sos
- `/cancelar` → cancela una carga de crédito a medio hacer

