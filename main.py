import os
import re
import asyncio
from io import BytesIO
from copy import copy
from datetime import datetime

from aiogram import Bot, Dispatcher, F
from aiogram.types import Message, BufferedInputFile
from aiogram.filters import CommandStart

from openpyxl import load_workbook


# ===================== CONFIG =====================
BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
SHEET_NAME = os.getenv("SHEET_NAME", "").strip()  # opsional
TIMEZONE_LABEL = os.getenv("TZ_LABEL", "WIB")

LOGIN_ID = os.getenv("LOGIN_ID", "").strip()
LOGIN_PSW = os.getenv("LOGIN_PSW", "").strip()

if not BOT_TOKEN:
    raise SystemExit("Missing BOT_TOKEN env")

if not LOGIN_ID or not LOGIN_PSW:
    raise SystemExit("Missing LOGIN_ID / LOGIN_PSW env (set in Railway Variables)")


bot = Bot(BOT_TOKEN)
dp = Dispatcher()

AREAS = [
    ("SLOT", 1, 4, 1),
    ("LIVEGAMES", 6, 9, 2),
    ("PRAGMATICPLAY", 11, 14, 3),
]

HEADER_ROW_SCAN_MAX = 80
TG_MAX_MSG = 3900  # aman di bawah 4096


# ===================== LOGIN SESSION =====================
# chat_id yang sudah login
LOGGED_IN = set()

# state login per chat
# chat_id -> {"step": "ASK_ID"|"ASK_PSW", "temp_id": "..."}
LOGIN_STATE = {}


def is_logged_in(chat_id: int) -> bool:
    return chat_id in LOGGED_IN


def reset_login(chat_id: int):
    LOGIN_STATE.pop(chat_id, None)
    LOGGED_IN.discard(chat_id)


# ===================== NORMALIZE =====================
def norm_userid(v):
    """
    Normalisasi biar duplikat ketangkep semua:
    - trim, lower
    - buang zero-width & BOM
    - buang semua spasi (termasuk di tengah)
    """
    if v is None:
        return ""
    s = str(v)
    s = s.replace("\u200b", "").replace("\ufeff", "")  # zero-width, BOM
    s = s.strip().lower()
    s = re.sub(r"\s+", "", s)  # hapus spasi/tab/newline
    return s


def parse_int(v):
    if v is None:
        return 0
    if isinstance(v, (int, float)):
        return int(v)
    s = re.sub(r"[^\d\-]", "", str(v))
    try:
        return int(s) if s else 0
    except:
        return 0


# ===================== SCAN HEADER & DATA (UNLIMITED) =====================
def find_header_row(ws, col):
    for r in range(1, min(HEADER_ROW_SCAN_MAX, ws.max_row) + 1):
        v = ws.cell(r, col).value
        if v and str(v).strip().upper() == "USERID":
            return r
    return None


def find_data_end_row(ws, start_row, sc, ec):
    """
    UNLIMITED: cari baris terakhir yang punya data di area (sc..ec)
    Aman walau ada gap kosong di tengah.
    """
    last = start_row - 1
    maxr = ws.max_row
    for r in range(start_row, maxr + 1):
        row_vals = [ws.cell(r, c).value for c in range(sc, ec + 1)]
        if any(v is not None and str(v).strip() != "" for v in row_vals):
            last = r
    return last


# ===================== PRESERVE FORMAT =====================
def snapshot_rows(ws, sr, er, sc, ec):
    out = []
    for r in range(sr, er + 1):
        row = []
        for c in range(sc, ec + 1):
            cell = ws.cell(r, c)
            row.append({
                "value": cell.value,
                "style": copy(cell._style),
            })
        out.append(row)
    return out


def write_rows(ws, sr, sc, rows):
    for i, row in enumerate(rows):
        for j, cell in enumerate(row):
            c = ws.cell(sr + i, sc + j)
            c.value = cell["value"]
            c._style = copy(cell["style"])


def clear_rows(ws, sr, er, sc, ec):
    if sr > er:
        return
    for r in range(sr, er + 1):
        for c in range(sc, ec + 1):
            ws.cell(r, c).value = None


# ===================== CORE =====================
def process_workbook(data: bytes):
    wb = load_workbook(BytesIO(data))
    ws = wb[SHEET_NAME] if SHEET_NAME and SHEET_NAME in wb.sheetnames else wb.active

    occ = []
    meta = {}

    for name, sc, ec, prio in AREAS:
        hr = find_header_row(ws, sc)
        if not hr:
            continue
        ds = hr + 1
        de = find_data_end_row(ws, ds, sc, ec)
        meta[name] = (sc, ec, ds, de)

        if de < ds:
            continue

        for r in range(ds, de + 1):
            uid = ws.cell(r, sc).value
            key = norm_userid(uid)
            if not key:
                continue
            occ.append({
                "key": key,
                "uid": str(uid).strip(),
                "area": name,
                "prio": prio,
                "row": r,
                "bonus": parse_int(ws.cell(r, ec).value),
            })

    by_uid = {}
    for o in occ:
        by_uid.setdefault(o["key"], []).append(o)

    delete = {a[0]: set() for a in AREAS}
    report_rows = []

    for _uid_key, items in by_uid.items():
        if len(items) <= 1:
            continue

        # keep: bonus terbesar; tie: priority kecil (SLOT dulu)
        items.sort(key=lambda x: (-x["bonus"], x["prio"], x["row"]))
        keep = items[0]

        for x in items[1:]:
            delete[x["area"]].add(x["row"])
            report_rows.append({
                "uid": x["uid"],
                "rm_area": x["area"],
                "rm_bonus": x["bonus"],
                "kp_area": keep["area"],
                "kp_bonus": keep["bonus"],
            })

    # rewrite per area (tidak geser area lain)
    for area, rows in delete.items():
        if not rows or area not in meta:
            continue

        sc, ec, ds, de = meta[area]
        if de < ds:
            continue

        snap = snapshot_rows(ws, ds, de, sc, ec)
        keep_rows = [snap[i] for i, r in enumerate(range(ds, de + 1)) if r not in rows]
        write_rows(ws, ds, sc, keep_rows)
        clear_rows(ws, ds + len(keep_rows), de, sc, ec)

    out = BytesIO()
    wb.save(out)

    # report text
    now = datetime.now().strftime("%d %B %Y %H:%M")
    header_lines = [
        "LAPORAN PENGHAPUSAN USERID DUPLIKAT",
        f"Tanggal : {now} ({TIMEZONE_LABEL})",
        f"Sheet   : {ws.title}",
        "",
    ]

    detail_lines = []
    for r in sorted(report_rows, key=lambda x: (x["uid"].lower(), x["rm_area"])):
        detail_lines += [
            "------------------------------------------",
            f"USERID        : {r['uid']}",
            f"DIHAPUS DARI  : {r['rm_area']}",
            f"BONUS DIHAPUS : {r['rm_bonus']:,}".replace(",", "."),
            f"DISIMPAN      : {r['kp_area']}",
            f"BONUS DISIMPAN: {r['kp_bonus']:,}".replace(",", "."),
        ]

    if report_rows:
        footer = [
            "------------------------------------------",
            f"Total baris dihapus : {len(report_rows)}",
        ]
    else:
        footer = ["Tidak ada USERID duplikat."]

    report_text = "\n".join(header_lines + detail_lines + footer)
    return out.getvalue(), report_text, len(report_rows)


# ===================== PROGRESS UI =====================
async def set_progress(msg: Message, pct: int, text: str):
    try:
        await msg.edit_text(f"⏳ Progress: {pct}%\n{text}")
    except:
        pass


def process_workbook_with_progress(raw: bytes, loop, status_msg: Message):
    def push(p, t):
        asyncio.run_coroutine_threadsafe(set_progress(status_msg, p, t), loop)

    push(25, "Membuka & membaca Excel (unlimited scan)…")
    cleaned, report_text, deleted_count = process_workbook(raw)
    push(85, "Menyimpan hasil Excel…")
    push(92, "Menyiapkan laporan…")
    return cleaned, report_text, deleted_count


def short_summary_from_report(report_text: str, deleted_count: int) -> str:
    head = "\n".join(report_text.splitlines()[:8])
    return (
        f"{head}\n\n"
        f"Ringkas: total baris dihapus = {deleted_count}\n"
        f"(Laporan lengkap dikirim sebagai file .txt)"
    )


# ===================== BOT =====================
@dp.message(CommandStart())
async def start(m: Message):
    chat_id = m.chat.id
    # mulai flow login
    LOGIN_STATE[chat_id] = {"step": "ASK_ID"}
    LOGGED_IN.discard(chat_id)

    await m.reply(
        "🔐 <b>LOGIN AKSES</b>\n\n"
        "Silakan masukkan <b>ID</b>:",
        parse_mode="HTML"
    )


@dp.message(F.text == "/logout")
async def logout(m: Message):
    reset_login(m.chat.id)
    await m.reply("🚪 Logout berhasil. Ketik /start untuk login lagi.")


@dp.message(F.text)
async def handle_text(m: Message):
    """
    Handler untuk step login:
    - Setelah /start: minta ID
    - Setelah ID: minta PSW
    """
    chat_id = m.chat.id
    if is_logged_in(chat_id):
        return  # sudah login, teks biasa diabaikan

    state = LOGIN_STATE.get(chat_id)
    if not state:
        return  # user belum /start

    text = (m.text or "").strip()

    if state.get("step") == "ASK_ID":
        state["temp_id"] = text
        state["step"] = "ASK_PSW"
        await m.reply("🔑 Silakan masukkan <b>Password</b>:", parse_mode="HTML")
        return

    if state.get("step") == "ASK_PSW":
        input_id = state.get("temp_id", "")
        input_psw = text

        if input_id == LOGIN_ID and input_psw == LOGIN_PSW:
            LOGGED_IN.add(chat_id)
            LOGIN_STATE.pop(chat_id, None)
            await m.reply(
                "✅ <b>Login berhasil</b>\n\n"
                "Sekarang silakan kirim file <b>.xlsx</b> untuk diproses.\n"
                "Jika ada kendala HUB ( 👑 @SIREGAR8008).",
                parse_mode="HTML"
            )
        else:
            # reset ulang
            LOGIN_STATE[chat_id] = {"step": "ASK_ID"}
            await m.reply(
                "❌ <b>ID atau Password salah</b>\n\n"
                "Silakan masukkan <b>ID</b> lagi:",
                parse_mode="HTML"
            )


@dp.message(F.document)
async def handle_file(m: Message):
    # wajib login dulu
    if not is_logged_in(m.chat.id):
        await m.reply("🔒 Silakan login dulu. Ketik /start")
        return

    document = m.document
    if not document:
        return

    fname = (document.file_name or "").lower()
    if not fname.endswith(".xlsx"):
        await m.reply("File harus .xlsx")
        return

    status = await m.reply("⏳ Progress: 0%\nMenerima file…")

    try:
        await set_progress(status, 5, "Mengunduh file dari Telegram…")
        f = await bot.get_file(document.file_id)
        raw = (await bot.download_file(f.file_path)).read()

        await set_progress(status, 15, "Mulai proses (jangan tutup chat)…")

        loop = asyncio.get_running_loop()
        cleaned, report_text, deleted_count = await asyncio.to_thread(
            process_workbook_with_progress, raw, loop, status
        )

        await set_progress(status, 95, "Mengirim hasil ke Telegram…")

        # Ringkasan singkat (aman)
        await m.reply(f"<pre>{short_summary_from_report(report_text, deleted_count)}</pre>", parse_mode="HTML")

        # Laporan lengkap TXT
        rep_name = (document.file_name or "report.xlsx").replace(".xlsx", "") + "_REPORT.txt"
        rep_file = BufferedInputFile(report_text.encode("utf-8"), filename=rep_name)
        await bot.send_document(m.chat.id, rep_file, caption="📄 Laporan lengkap (TXT).")

        # Excel hasil
        filename = (document.file_name or "file.xlsx").replace(".xlsx", "") + "_CLEAN.xlsx"
        await bot.send_document(
            m.chat.id,
            BufferedInputFile(cleaned, filename=filename),
            caption="✅ Selesai. File Excel sudah dibersihkan (format aman)."
        )

        await set_progress(status, 100, "Selesai ✅")

    except Exception as e:
        await status.edit_text(f"❌ Error: <code>{str(e)}</code>", parse_mode="HTML")


async def main():
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
