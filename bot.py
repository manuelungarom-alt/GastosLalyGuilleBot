import os
import re
import json
import logging
import unicodedata
from io import BytesIO
from datetime import datetime
from calendar import month_name

import openpyxl
import dropbox
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    CallbackQueryHandler,
    ConversationHandler,
    ContextTypes,
    filters,
)

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("bot_padres")

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------
TELEGRAM_TOKEN = os.environ["TELEGRAM_TOKEN"]
DROPBOX_REFRESH_TOKEN = os.environ["DROPBOX_REFRESH_TOKEN"]
DROPBOX_APP_KEY = os.environ["DROPBOX_APP_KEY"]
DROPBOX_APP_SECRET = os.environ["DROPBOX_APP_SECRET"]
EXCEL_PATH = os.environ.get("EXCEL_PATH", "/Gastos_Padres.xlsx")
USERS_PATH = os.environ.get("USERS_PATH", "/usuarios.json")
WEBHOOK_URL = os.environ["WEBHOOK_URL"].rstrip("/")

ALL_NAMES = ["Guille", "Laly"]

# Debe coincidir EXACTO con la lista usada al armar el Excel
RUBROS = [
    "Super", "Farmacia", "Entretenimiento", "Gym", "Peluquería", "Regalos",
    "Valeria", "Transporte", "Salidas nuestras", "Salida familia",
    "Ofrendas ICE", "Ofrendas extraordinarias", "Ofrenda ComFe",
    "Ofrenda Sánchez", "Mastercheff/PPC", "Ropa arreglos", "Salud", "Auto",
    "Ropa", "Cafecitos", "Cable WiFi", "Expensas", "Luz", "Gas", "Netflix",
    "Seguro", "Teléfono Brenda", "Teléfono Sol", "Teléfono Laly",
    "Otros", "Ahorro Gustos", "Fondo de emergencia",
]
RUBRO_DEFAULT = "Otros"

RESUMEN_START_ROW = 5
DETAIL_HEADER_ROW = RESUMEN_START_ROW + len(RUBROS) + 3
DETAIL_START_ROW = DETAIL_HEADER_ROW + 2

TARJETAS = ["Visa", "Master", "American"]
BANCOS = ["Santander", "Galicia", "BBVA", "SuperVielle", "BNA"]

MEDIOS = {
    "efectivo": "Efectivo",
    "debito": "Débito",
    "débito": "Débito",
    "transferencia": "Transferencia",
    "credito": "Crédito",
    "crédito": "Crédito",
}
RETIRO_WORDS = ["retiro", "retiré", "retire", "saque", "saqué", "saco"]
INGRESO_WORDS = ["ingreso", "ingresé", "ingrese", "cobre", "cobré", "cobro"]

MESES_ES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
}

# Estados de la conversacion de credito
TARJETA, BANCO, CUOTAS, MES, RUBRO_SELECT, MEDIO_SELECT = range(6)
MEDIOS_BOTONES = ["Efectivo", "Débito", "Transferencia", "Crédito"]

dbx = dropbox.Dropbox(
    oauth2_refresh_token=DROPBOX_REFRESH_TOKEN,
    app_key=DROPBOX_APP_KEY,
    app_secret=DROPBOX_APP_SECRET,
)


ACCENT_MAP = {"a": "[aá]", "e": "[eé]", "i": "[ií]", "o": "[oó]", "u": "[uúü]"}


def patron_sin_acentos(palabra: str) -> str:
    return "".join(ACCENT_MAP.get(c, re.escape(c)) for c in palabra)


def quitar_acentos(s: str) -> str:
    return "".join(
        c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn"
    )


# ---------------------------------------------------------------------------
# Dropbox helpers
# ---------------------------------------------------------------------------
def load_users() -> dict:
    try:
        _, res = dbx.files_download(USERS_PATH)
        return json.loads(res.content.decode("utf-8"))
    except Exception as e:
        log.warning(f"No se pudo leer {USERS_PATH} (puede ser normal si aun no existe): {e}")
        return {}


def save_users(users: dict):
    dbx.files_upload(
        json.dumps(users, ensure_ascii=False, indent=2).encode("utf-8"),
        USERS_PATH,
        mode=dropbox.files.WriteMode.overwrite,
    )


def download_excel() -> openpyxl.Workbook:
    _, res = dbx.files_download(EXCEL_PATH)
    return openpyxl.load_workbook(BytesIO(res.content))


def upload_excel(wb: openpyxl.Workbook):
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    dbx.files_upload(buf.read(), EXCEL_PATH, mode=dropbox.files.WriteMode.overwrite)


def first_empty_row(ws, start, col=1) -> int:
    r = start
    while ws.cell(row=r, column=col).value not in (None, ""):
        r += 1
    return r


def fmt(n: float) -> str:
    return f"${n:,.0f}".replace(",", ".")


MESES_ES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
}


def parse_nombre_mes(texto: str) -> str | None:
    """Convierte 'agosto' o 'agosto2026' en 'YYYY-MM'."""
    texto_sa = quitar_acentos(texto.strip().lower())
    m = re.match(r"([a-z]+)\s*(\d{4})?", texto_sa)
    if not m:
        return None
    nombre_mes, anio_str = m.group(1), m.group(2)
    mes_num = MESES_ES.get(nombre_mes)
    if not mes_num:
        return None
    if anio_str:
        anio = int(anio_str)
    else:
        hoy = datetime.now()
        anio = hoy.year if mes_num >= hoy.month else hoy.year + 1
    return f"{anio:04d}-{mes_num:02d}"


def mes_sheet_name(dt: datetime) -> str:
    return dt.strftime("%Y-%m")


def parse_mes_input(text: str) -> str | None:
    """Convierte 'agosto' o 'agosto 2026' en nombre de hoja 'YYYY-MM'."""
    text_low = quitar_acentos(text.strip().lower())
    partes = text_low.split()
    if not partes:
        return None
    nombre_mes = partes[0]
    mes_num = MESES_ES.get(nombre_mes)
    if not mes_num:
        return None
    if len(partes) > 1 and partes[1].isdigit():
        anio = int(partes[1])
    else:
        hoy = datetime.now()
        anio = hoy.year if mes_num >= hoy.month else hoy.year + 1
    return f"{anio:04d}-{mes_num:02d}"


def siguiente_mes(sheet_name: str) -> str:
    anio, mes = map(int, sheet_name.split("-"))
    mes += 1
    if mes > 12:
        mes = 1
        anio += 1
    return f"{anio:04d}-{mes:02d}"


# ---------------------------------------------------------------------------
# Parseo del mensaje
# ---------------------------------------------------------------------------
def detectar_rubro(text_low_sin_acentos: str) -> str | None:
    for rubro in RUBROS:
        rubro_norm = quitar_acentos(rubro.lower())
        if re.search(rf"\b{re.escape(rubro_norm)}\b", text_low_sin_acentos):
            return rubro
    return None


def parse_monto(s: str) -> float:
    """Interpreta '50.000' (miles) o '2479054,80' (decimales) correctamente."""
    partes = re.split(r"[.,]", s)
    if len(partes) == 1:
        return float(partes[0])
    ultima = partes[-1]
    if len(ultima) in (1, 2):
        entero = "".join(partes[:-1])
        return float(f"{entero}.{ultima}")
    return float("".join(partes))


def parse_message(text: str) -> dict | None:
    text_low = text.lower()
    text_low_sa = quitar_acentos(text_low)

    m = re.search(r"(-)?\s*\$?\s*(\d+(?:[.,]\d{3})*(?:[.,]\d{1,2})?)", text)
    if not m:
        return None
    try:
        monto = parse_monto(m.group(2))
    except ValueError:
        return None
    is_reintegro = m.group(1) == "-"

    is_ingreso = any(w in text_low_sa for w in INGRESO_WORDS)
    rubro = detectar_rubro(text_low_sa) if not is_ingreso else None

    medio = "Transferencia"
    medio_encontrado = None
    for k, v in MEDIOS.items():
        if k in text_low_sa:
            medio = v
            medio_encontrado = k
            break

    palabras_a_sacar = [quitar_acentos(r.lower()) for r in RUBROS] + INGRESO_WORDS
    if medio_encontrado:
        palabras_a_sacar.append(medio_encontrado)
    motivo = text.replace(m.group(0), "")
    for palabra in palabras_a_sacar:
        motivo = re.sub(rf"\b{patron_sin_acentos(palabra)}\b", "", motivo, flags=re.IGNORECASE)
    motivo = re.sub(r"\s+", " ", motivo).strip(" ,.-")
    if not motivo:
        motivo = "Sin descripción"

    return {
        "monto": monto,
        "rubro": rubro,
        "is_ingreso": is_ingreso,
        "is_reintegro": is_reintegro,
        "medio": medio,
        "medio_detectado": medio_encontrado is not None,
        "motivo": motivo,
    }


# ---------------------------------------------------------------------------
# Escritura en Excel
# ---------------------------------------------------------------------------
def registrar_fila(wb, sheet_name, fecha, tipo, rubro, monto, motivo, medio,
                    persona, tarjeta="", banco="", cuota_num="", total_cuotas=""):
    if sheet_name not in wb.sheetnames:
        return False
    ws = wb[sheet_name]
    r = first_empty_row(ws, start=DETAIL_START_ROW, col=1)
    ws.cell(row=r, column=1, value=fecha)
    ws.cell(row=r, column=1).number_format = "DD/MM/YYYY"
    ws.cell(row=r, column=2, value=tipo)
    ws.cell(row=r, column=3, value=rubro or "")
    ws.cell(row=r, column=4, value=monto)
    ws.cell(row=r, column=4).number_format = "$#,##0"
    ws.cell(row=r, column=5, value=motivo)
    ws.cell(row=r, column=6, value=medio)
    ws.cell(row=r, column=7, value=persona)
    ws.cell(row=r, column=8, value=tarjeta)
    ws.cell(row=r, column=9, value=banco)
    ws.cell(row=r, column=10, value=cuota_num)
    ws.cell(row=r, column=11, value=total_cuotas)
    return True


def calcular_totales_mes(wb, sheet_name):
    if sheet_name not in wb.sheetnames:
        return None
    ws = wb[sheet_name]
    totales = {r: 0.0 for r in RUBROS}
    ingresos = egresos = 0.0
    r = DETAIL_START_ROW
    while ws.cell(row=r, column=1).value not in (None, ""):
        tipo = ws.cell(row=r, column=2).value
        rubro = ws.cell(row=r, column=3).value
        monto = ws.cell(row=r, column=4).value or 0
        if tipo == "Ingreso":
            ingresos += monto
        elif tipo in ("Egreso", "Reintegro"):
            egresos += monto
            if rubro in totales:
                totales[rubro] += monto
        r += 1
    return {"ingresos": ingresos, "egresos": egresos, "balance": ingresos - egresos, "rubros": totales}


# ---------------------------------------------------------------------------
# Handlers basicos
# ---------------------------------------------------------------------------
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = str(update.effective_chat.id)
    users = load_users()
    if chat_id in users:
        await update.message.reply_text(f"Hola {users[chat_id]}, ya te tengo registrado ✅")
        return
    buttons = [[InlineKeyboardButton(n, callback_data=f"reg:{n}")] for n in ALL_NAMES]
    await update.message.reply_text(
        "¡Hola! ¿Quién sos?", reply_markup=InlineKeyboardMarkup(buttons)
    )


async def register_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    name = query.data.split(":")[1]
    chat_id = str(query.message.chat_id)
    users = load_users()
    users[chat_id] = name
    save_users(users)
    await query.answer()
    await query.edit_message_text(f"Listo, quedaste registrado como {name} ✅")


async def reset_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = str(update.effective_chat.id)
    users = load_users()
    if chat_id in users:
        del users[chat_id]
        save_users(users)
    await start(update, context)


def calcular_gasto_persona_mes(wb, sheet_name, nombre_persona: str) -> float:
    if sheet_name not in wb.sheetnames:
        return 0.0
    ws = wb[sheet_name]
    total = 0.0
    r = DETAIL_START_ROW
    while ws.cell(row=r, column=1).value not in (None, ""):
        tipo = ws.cell(row=r, column=2).value
        persona = ws.cell(row=r, column=7).value
        monto = ws.cell(row=r, column=4).value or 0
        if tipo in ("Egreso", "Reintegro") and persona == nombre_persona:
            total += monto
        r += 1
    return total


async def total_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    texto_comando = update.message.text.split()[0][1:]  # sin la barra "/"
    sheet_name = mes_sheet_name(datetime.now())

    wb = download_excel()
    t = calcular_totales_mes(wb, sheet_name)
    if t is None:
        await update.message.reply_text(f"Todavía no hay una hoja armada para el mes actual ({sheet_name}).")
        return

    sufijo = texto_comando[len("total"):].strip()
    if not sufijo:
        lineas = [f"📊 *Rubros - {sheet_name}*"]
        for rubro, monto in t["rubros"].items():
            if monto:
                lineas.append(f"{rubro}: {fmt(monto)}")
        lineas.append("")
        lineas.append(f"Ingresos: {fmt(t['ingresos'])}")
        lineas.append(f"Total gastado: {fmt(t['egresos'])}")
        lineas.append(f"Balance: {fmt(t['balance'])}")
        await update.message.reply_text("\n".join(lineas), parse_mode="Markdown")
        return

    sufijo_norm = quitar_acentos(sufijo.lower())

    mes_pedido = parse_nombre_mes(sufijo)
    if mes_pedido:
        tm = calcular_totales_mes(wb, mes_pedido)
        if tm is None:
            await update.message.reply_text(f"Todavía no hay una hoja armada para {mes_pedido}.")
            return
        msg = (
            f"📊 *{mes_pedido}*\n"
            f"Ingresos: {fmt(tm['ingresos'])}\n"
            f"Total gastado: {fmt(tm['egresos'])}\n"
            f"Balance: {fmt(tm['balance'])}\n"
        )
        await update.message.reply_text(msg, parse_mode="Markdown")
        return

    encontrado = None
    for rubro in RUBROS:
        if quitar_acentos(rubro.lower()).replace(" ", "") == sufijo_norm.replace(" ", ""):
            encontrado = rubro
            break
    if not encontrado:
        persona_encontrada = None
        for persona in ALL_NAMES:
            if quitar_acentos(persona.lower()) == sufijo_norm:
                persona_encontrada = persona
                break
        if persona_encontrada:
            gasto = calcular_gasto_persona_mes(wb, sheet_name, persona_encontrada)
            await update.message.reply_text(
                f"{persona_encontrada} gastó {fmt(gasto)} en {sheet_name}"
            )
            return
        await update.message.reply_text(f"No encontré el rubro ni la persona '{sufijo}'.")
        return
    await update.message.reply_text(f"{encontrado} ({sheet_name}): {fmt(t['rubros'][encontrado])}")


# ---------------------------------------------------------------------------
# Mensaje normal (no credito) e inicio de la conversacion de credito
# ---------------------------------------------------------------------------
async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = str(update.effective_chat.id)
    users = load_users()
    nombre = users.get(chat_id)
    if not nombre:
        await update.message.reply_text("Antes que nada, decime quién sos con /start")
        return ConversationHandler.END

    text = update.message.text or ""
    parsed = parse_message(text)
    if not parsed:
        await update.message.reply_text(
            "No pude entender el monto. Probá algo como: '5000 super efectivo'"
        )
        return ConversationHandler.END

    if parsed["is_ingreso"]:
        wb = download_excel()
        sheet_name = mes_sheet_name(datetime.now())
        ok = registrar_fila(
            wb, sheet_name, datetime.now(), "Ingreso", "", parsed["monto"],
            parsed["motivo"], parsed["medio"], nombre,
        )
        if not ok:
            await update.message.reply_text(f"No encontré la hoja del mes actual ({sheet_name}).")
            return ConversationHandler.END
        upload_excel(wb)
        await update.message.reply_text(f"Listo ✅ Ingreso de {fmt(parsed['monto'])} anotado")
        return ConversationHandler.END

    # --- Egreso o Reintegro: guardamos lo que sabemos y preguntamos lo que falte ---
    tipo_mov = "Reintegro" if parsed["is_reintegro"] else "Egreso"
    context.user_data["pendiente"] = {
        "nombre": nombre,
        "monto": parsed["monto"],
        "rubro": parsed["rubro"],
        "motivo": parsed["motivo"],
        "tipo": tipo_mov,
        "medio": parsed["medio"],
        "medio_detectado": parsed["medio_detectado"],
    }

    if not parsed["rubro"]:
        return await preguntar_rubro(update, context)

    if tipo_mov == "Reintegro":
        return await finalizar_movimiento(update, context)

    if not parsed["medio_detectado"]:
        return await preguntar_medio(update, context)

    if parsed["medio"] == "Crédito":
        return await preguntar_tarjeta(update, context)

    return await finalizar_movimiento(update, context)


# ---------------------------------------------------------------------------
# Preguntas encadenadas cuando falta info: rubro -> medio -> (credito) tarjeta...
# ---------------------------------------------------------------------------
async def preguntar_rubro(update: Update, context: ContextTypes.DEFAULT_TYPE):
    filas = []
    for i in range(0, len(RUBROS), 2):
        par = RUBROS[i:i + 2]
        filas.append([InlineKeyboardButton(r, callback_data=f"rubro:{r}") for r in par])
    await update.effective_message.reply_text(
        "¿Qué rubro es?", reply_markup=InlineKeyboardMarkup(filas)
    )
    return RUBRO_SELECT


async def preguntar_medio(update: Update, context: ContextTypes.DEFAULT_TYPE):
    buttons = [[InlineKeyboardButton(m, callback_data=f"medio:{m}")] for m in MEDIOS_BOTONES]
    await update.effective_message.reply_text(
        "¿Medio de pago?", reply_markup=InlineKeyboardMarkup(buttons)
    )
    return MEDIO_SELECT


async def preguntar_tarjeta(update: Update, context: ContextTypes.DEFAULT_TYPE):
    buttons = [[InlineKeyboardButton(t, callback_data=f"tarjeta:{t}")] for t in TARJETAS]
    await update.effective_message.reply_text(
        "¿Qué tarjeta usaste?", reply_markup=InlineKeyboardMarkup(buttons)
    )
    return TARJETA


async def finalizar_movimiento(update: Update, context: ContextTypes.DEFAULT_TYPE):
    pend = context.user_data["pendiente"]
    wb = download_excel()
    sheet_name = mes_sheet_name(datetime.now())
    es_reintegro = pend["tipo"] == "Reintegro"
    monto_guardar = -pend["monto"] if es_reintegro else pend["monto"]
    medio_guardar = "" if es_reintegro else pend["medio"]
    ok = registrar_fila(
        wb, sheet_name, datetime.now(), pend["tipo"], pend["rubro"], monto_guardar,
        pend["motivo"], medio_guardar, pend["nombre"],
    )
    if not ok:
        await update.effective_message.reply_text(f"No encontré la hoja del mes actual ({sheet_name}).")
    else:
        upload_excel(wb)
        if es_reintegro:
            await update.effective_message.reply_text(
                f"Listo ✅ Reintegro de {fmt(pend['monto'])} en {pend['rubro']} (se descuenta del rubro)"
            )
        else:
            await update.effective_message.reply_text(
                f"Listo ✅ Gasto de {fmt(pend['monto'])} en {pend['rubro']} ({pend['medio']})"
            )
    context.user_data.pop("pendiente", None)
    return ConversationHandler.END


async def rubro_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    rubro = query.data.split(":", 1)[1]
    context.user_data["pendiente"]["rubro"] = rubro
    await query.answer()
    await query.edit_message_text(f"Rubro: {rubro}")

    pend = context.user_data["pendiente"]
    if pend["tipo"] == "Reintegro":
        return await finalizar_movimiento(update, context)
    if not pend["medio_detectado"]:
        return await preguntar_medio(update, context)
    if pend["medio"] == "Crédito":
        return await preguntar_tarjeta(update, context)
    return await finalizar_movimiento(update, context)


async def medio_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    medio = query.data.split(":", 1)[1]
    context.user_data["pendiente"]["medio"] = medio
    await query.answer()
    await query.edit_message_text(f"Medio de pago: {medio}")

    if medio == "Crédito":
        return await preguntar_tarjeta(update, context)
    return await finalizar_movimiento(update, context)


# ---------------------------------------------------------------------------
# Conversacion de credito: tarjeta -> banco -> cuotas -> mes
# ---------------------------------------------------------------------------
async def tarjeta_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    tarjeta = query.data.split(":")[1]
    context.user_data["pendiente"]["tarjeta"] = tarjeta
    await query.answer()
    buttons = [[InlineKeyboardButton(b, callback_data=f"banco:{b}")] for b in BANCOS]
    await query.edit_message_text(f"Tarjeta: {tarjeta}\n¿De qué banco?")
    await query.message.reply_text("Elegí el banco:", reply_markup=InlineKeyboardMarkup(buttons))
    return BANCO


async def banco_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    banco = query.data.split(":")[1]
    context.user_data["pendiente"]["banco"] = banco
    await query.answer()
    await query.edit_message_text(f"Banco: {banco}\n¿Cuántas cuotas? (escribí el número)")
    return CUOTAS


async def cuotas_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    texto = update.message.text.strip()
    if not texto.isdigit() or int(texto) < 1:
        await update.message.reply_text("Escribí un número válido de cuotas (ej. 1, 3, 12).")
        return CUOTAS
    context.user_data["pendiente"]["cuotas"] = int(texto)
    await update.message.reply_text(
        "¿En qué mes empieza a cobrarse la primera cuota? (ej. 'agosto' o 'agosto 2026')"
    )
    return MES


async def mes_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    texto = update.message.text.strip()
    sheet_name = parse_mes_input(texto)
    if not sheet_name:
        await update.message.reply_text("No entendí el mes. Escribilo así: 'agosto' o 'agosto 2026'.")
        return MES

    pend = context.user_data.get("pendiente")
    if not pend:
        await update.message.reply_text("Se perdió el gasto en curso, probá de nuevo desde cero.")
        return ConversationHandler.END

    cuotas = pend["cuotas"]
    monto_total = pend["monto"]
    monto_cuota = round(monto_total / cuotas)
    diferencia = monto_total - monto_cuota * cuotas  # ajuste de redondeo en la ultima cuota

    wb = download_excel()
    hoja_actual = sheet_name
    faltantes = []
    for i in range(cuotas):
        monto_i = monto_cuota + (diferencia if i == cuotas - 1 else 0)
        ok = registrar_fila(
            wb, hoja_actual, datetime.now(), "Egreso", pend["rubro"], monto_i,
            pend["motivo"], "Crédito", pend["nombre"],
            tarjeta=pend["tarjeta"], banco=pend["banco"],
            cuota_num=i + 1, total_cuotas=cuotas,
        )
        if not ok:
            faltantes.append(hoja_actual)
        hoja_actual = siguiente_mes(hoja_actual)

    upload_excel(wb)

    if faltantes:
        await update.message.reply_text(
            f"Listo ✅ pero ojo: no encontré hoja para {', '.join(faltantes)} (no se cargaron esas cuotas)."
        )
    else:
        await update.message.reply_text(
            f"Listo ✅ {pend['rubro']}: {fmt(monto_total)} en {cuotas} cuota(s) de {fmt(monto_cuota)}, "
            f"empezando en {sheet_name} ({pend['tarjeta']} {pend['banco']})"
        )

    context.user_data.pop("pendiente", None)
    return ConversationHandler.END


async def cancelar(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.pop("pendiente", None)
    await update.message.reply_text("Cancelado.")
    return ConversationHandler.END


# ---------------------------------------------------------------------------
# Arranque en modo webhook
# ---------------------------------------------------------------------------
def main():
    application = Application.builder().token(TELEGRAM_TOKEN).build()

    conv_handler = ConversationHandler(
        entry_points=[MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message)],
        states={
            RUBRO_SELECT: [CallbackQueryHandler(rubro_callback, pattern=r"^rubro:")],
            MEDIO_SELECT: [CallbackQueryHandler(medio_callback, pattern=r"^medio:")],
            TARJETA: [CallbackQueryHandler(tarjeta_callback, pattern=r"^tarjeta:")],
            BANCO: [CallbackQueryHandler(banco_callback, pattern=r"^banco:")],
            CUOTAS: [MessageHandler(filters.TEXT & ~filters.COMMAND, cuotas_handler)],
            MES: [MessageHandler(filters.TEXT & ~filters.COMMAND, mes_handler)],
        },
        fallbacks=[CommandHandler("cancelar", cancelar)],
    )

    application.add_handler(CommandHandler("start", start))
    application.add_handler(CommandHandler("reset", reset_cmd))
    application.add_handler(MessageHandler(filters.Regex(r"^/total") & filters.COMMAND, total_cmd))
    application.add_handler(CallbackQueryHandler(register_callback, pattern=r"^reg:"))
    application.add_handler(conv_handler)

    port = int(os.environ.get("PORT", 10000))
    log.info("Bot arrancado en modo webhook...")
    application.run_webhook(
        listen="0.0.0.0",
        port=port,
        url_path=TELEGRAM_TOKEN,
        webhook_url=f"{WEBHOOK_URL}/{TELEGRAM_TOKEN}",
    )


if __name__ == "__main__":
    main()
