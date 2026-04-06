"""
📸 Shoot & Edit Tracker Bot

Flow:
  - /start  → First time: asks name, registers employee (once only)
              Returning:  shows welcome + tells them to use /log
  - /log    → Select client → Select work type → Enter details → Confirm
              Every confirmed entry instantly updates tracker_live.xlsx

Excel file (tracker_live.xlsx) has:
  - "All Entries"  sheet  → every entry from every employee
  - "Summary"      sheet  → per-employee counts by work type & client (current month)
  - One sheet per employee with their personal log

Requirements:
    pip install python-telegram-bot==20.7 openpyxl

Setup:
    1. Get BOT_TOKEN from @BotFather on Telegram
    2. Replace BOT_TOKEN below
    3. Edit CLIENTS list with your actual client names
    4. Run: python shoot_edit_tracker_bot.py
"""

import json, os, logging
from datetime import datetime
from collections import defaultdict

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, CallbackQueryHandler,
    MessageHandler, filters, ContextTypes, ConversationHandler
)

# ═══════════════════════════════════════════════════════════════
#  CONFIG  —  edit these
# ═══════════════════════════════════════════════════════════════
BOT_TOKEN  = "8539361287:AAGS94xsJEnKZWea_XMFb439h-UaZYFRCFs"   # from @BotFather
DATA_FILE  = "tracker_data.json"
USERS_FILE = "registered_users.json"
EXCEL_FILE = "tracker_live.xlsx"

CLIENTS = [
    "MBR",
    "Tanvika",
    "Poojitha",
    "Lakshmi Sarees",
    "Sapthavarnika",
    "Explorinn",
    "Amma Aashramam",
]

# ═══════════════════════════════════════════════════════════════
#  CONVERSATION STATES
# ═══════════════════════════════════════════════════════════════
ASK_NAME = 0
SELECT_CLIENT, SELECT_WORK_TYPE, ENTER_DETAILS, CONFIRM = range(1, 5)

logging.basicConfig(
    format="%(asctime)s - %(levelname)s - %(message)s",
    level=logging.INFO
)

# ═══════════════════════════════════════════════════════════════
#  EXCEL STYLES
# ═══════════════════════════════════════════════════════════════
COL_DARK   = "1F3864"
COL_MED    = "2E75B6"
COL_LTBLUE = "DDEEFF"
COL_GREEN  = "E2EFDA"
COL_YELLOW = "FFF2CC"
COL_ORANGE = "FCE4D6"
COL_GRAY   = "F2F2F2"
COL_WHITE  = "FFFFFF"

WORK_COLORS = {
    "Shoot":        COL_LTBLUE,
    "Edit":         COL_GREEN,
    "Shoot & Edit": COL_YELLOW,
    "Other":        COL_ORANGE,
}

def _border():
    s = Side(style="thin", color="BBBBBB")
    return Border(left=s, right=s, top=s, bottom=s)

def _header_cell(cell, text, bg=COL_DARK, fg=COL_WHITE):
    cell.value     = text
    cell.font      = Font(bold=True, color=fg, name="Arial", size=10)
    cell.fill      = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border    = _border()

def _data_cell(cell, value, bg=COL_WHITE, bold=False, center=False):
    cell.value     = value
    cell.font      = Font(name="Arial", size=10, bold=bold)
    cell.fill      = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(
        vertical="center",
        horizontal="center" if center else "left",
        wrap_text=True
    )
    cell.border    = _border()

# ═══════════════════════════════════════════════════════════════
#  USER REGISTRATION
# ═══════════════════════════════════════════════════════════════
def load_users() -> dict:
    if os.path.exists(USERS_FILE):
        with open(USERS_FILE) as f:
            return json.load(f)
    return {}

def save_users(u: dict):
    with open(USERS_FILE, "w") as f:
        json.dump(u, f, indent=2, ensure_ascii=False)

def is_registered(uid: str) -> bool:
    return uid in load_users()

def get_name(uid: str) -> str | None:
    return load_users().get(uid, {}).get("name")

def register_user(uid: str, name: str):
    u = load_users()
    u[uid] = {"name": name, "registered_at": datetime.now().strftime("%Y-%m-%d %H:%M")}
    save_users(u)

# ═══════════════════════════════════════════════════════════════
#  WORK DATA
# ═══════════════════════════════════════════════════════════════
def load_data() -> dict:
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE) as f:
            return json.load(f)
    return {}

def save_data(d: dict):
    with open(DATA_FILE, "w") as f:
        json.dump(d, f, indent=2, ensure_ascii=False)

def month_key() -> str:
    return datetime.now().strftime("%Y-%m")

def month_label() -> str:
    return datetime.now().strftime("%B %Y")

def add_entry(uid: str, name: str, client: str, work_type: str, details: str):
    d = load_data()
    m = month_key()
    d.setdefault(m, {})
    d[m].setdefault(uid, {"name": name, "entries": []})
    d[m][uid]["name"] = name   # keep in sync
    d[m][uid]["entries"].append({
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "date":      datetime.now().strftime("%d %b %Y"),
        "time":      datetime.now().strftime("%H:%M"),
        "client":    client,
        "work_type": work_type,
        "details":   details,
        "status":    "Done"
    })
    save_data(d)
    rebuild_excel()   # ← live update every time

# ═══════════════════════════════════════════════════════════════
#  LIVE EXCEL BUILDER
# ═══════════════════════════════════════════════════════════════
ALL_HEADERS   = ["#", "Employee", "Date", "Time", "Client", "Work Type", "Details", "Status", "Month"]
EMP_HEADERS   = ["#", "Date", "Time", "Client", "Work Type", "Details", "Status"]
SUM_HEADERS   = ["Employee", "Total", "Shoot", "Edit", "Shoot & Edit", "Other",
                 "Clients Worked", "Last Entry"]

ALL_WIDTHS    = [5,  22,  14,  8,  18,  14,  40,  10,  12]
EMP_WIDTHS    = [5,  14,  8,   18,  14,  40,  10]
SUM_WIDTHS    = [22, 8,   8,   8,   14,  8,   30,  18]

def _set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def _freeze_and_filter(ws, row=2):
    ws.freeze_panes = ws.cell(row=row, column=1)
    ws.auto_filter.ref = ws.dimensions

def rebuild_excel():
    """Recreate the entire Excel file from scratch with current data."""
    data  = load_data()
    users = load_users()

    wb = Workbook()

    # ── Sheet 1: All Entries ─────────────────────────────────────
    ws_all = wb.active
    ws_all.title = "All Entries"
    ws_all.row_dimensions[1].height = 28

    for col, h in enumerate(ALL_HEADERS, 1):
        _header_cell(ws_all.cell(1, col), h)
    _set_col_widths(ws_all, ALL_WIDTHS)

    row_num = 2
    serial  = 1
    for month in sorted(data.keys(), reverse=True):
        for uid, udata in data[month].items():
            name = udata["name"]
            for e in reversed(udata["entries"]):
                alt_bg = COL_GRAY if row_num % 2 == 0 else COL_WHITE
                wt_bg  = WORK_COLORS.get(e["work_type"], COL_WHITE)

                _data_cell(ws_all.cell(row_num, 1), serial,            alt_bg, center=True)
                _data_cell(ws_all.cell(row_num, 2), name,              alt_bg, bold=True)
                _data_cell(ws_all.cell(row_num, 3), e["date"],         alt_bg, center=True)
                _data_cell(ws_all.cell(row_num, 4), e["time"],         alt_bg, center=True)
                _data_cell(ws_all.cell(row_num, 5), e["client"],       alt_bg)
                _data_cell(ws_all.cell(row_num, 6), e["work_type"],    wt_bg,  center=True)
                _data_cell(ws_all.cell(row_num, 7), e["details"],      alt_bg)
                _data_cell(ws_all.cell(row_num, 8), e.get("status","Done"), COL_GREEN, center=True)
                _data_cell(ws_all.cell(row_num, 9),
                           datetime.strptime(month, "%Y-%m").strftime("%B %Y"),
                           alt_bg, center=True)

                ws_all.row_dimensions[row_num].height = 20
                row_num += 1
                serial  += 1

    _freeze_and_filter(ws_all)

    # ── Sheet 2: Summary (current month) ────────────────────────
    ws_sum = wb.create_sheet("📊 Summary")
    ws_sum.row_dimensions[1].height = 18
    ws_sum.row_dimensions[2].height = 28

    # Title banner
    ws_sum.merge_cells("A1:H1")
    title_cell = ws_sum["A1"]
    title_cell.value     = f"Team Summary — {month_label()}"
    title_cell.font      = Font(bold=True, color=COL_WHITE, name="Arial", size=13)
    title_cell.fill      = PatternFill("solid", start_color=COL_DARK)
    title_cell.alignment = Alignment(horizontal="center", vertical="center")

    for col, h in enumerate(SUM_HEADERS, 1):
        _header_cell(ws_sum.cell(2, col), h, bg=COL_MED)
    _set_col_widths(ws_sum, SUM_WIDTHS)

    cur_month = month_key()
    row_num = 3
    month_data = data.get(cur_month, {})

    for uid, udata in month_data.items():
        entries   = udata["entries"]
        name      = udata["name"]
        by_type   = defaultdict(int)
        clients   = set()
        last_ts   = ""
        for e in entries:
            by_type[e["work_type"]] += 1
            clients.add(e["client"])
            if e["timestamp"] > last_ts:
                last_ts = e["timestamp"]

        alt_bg = COL_GRAY if row_num % 2 == 0 else COL_WHITE

        _data_cell(ws_sum.cell(row_num, 1), name,                          alt_bg, bold=True)
        _data_cell(ws_sum.cell(row_num, 2), len(entries),                  COL_LTBLUE, center=True, bold=True)
        _data_cell(ws_sum.cell(row_num, 3), by_type.get("Shoot", 0),       COL_LTBLUE, center=True)
        _data_cell(ws_sum.cell(row_num, 4), by_type.get("Edit", 0),        COL_GREEN,  center=True)
        _data_cell(ws_sum.cell(row_num, 5), by_type.get("Shoot & Edit",0), COL_YELLOW, center=True)
        _data_cell(ws_sum.cell(row_num, 6), by_type.get("Other", 0),       COL_ORANGE, center=True)
        _data_cell(ws_sum.cell(row_num, 7), ", ".join(sorted(clients)),     alt_bg)
        _data_cell(ws_sum.cell(row_num, 8), last_ts,                        alt_bg, center=True)

        ws_sum.row_dimensions[row_num].height = 20
        row_num += 1

    # Totals row
    if month_data:
        all_entries = [e for ud in month_data.values() for e in ud["entries"]]
        by_type_total = defaultdict(int)
        for e in all_entries:
            by_type_total[e["work_type"]] += 1

        _header_cell(ws_sum.cell(row_num, 1), "TOTAL",                              COL_DARK)
        _header_cell(ws_sum.cell(row_num, 2), len(all_entries),                     COL_DARK)
        _header_cell(ws_sum.cell(row_num, 3), by_type_total.get("Shoot", 0),        COL_DARK)
        _header_cell(ws_sum.cell(row_num, 4), by_type_total.get("Edit", 0),         COL_DARK)
        _header_cell(ws_sum.cell(row_num, 5), by_type_total.get("Shoot & Edit", 0), COL_DARK)
        _header_cell(ws_sum.cell(row_num, 6), by_type_total.get("Other", 0),        COL_DARK)
        _header_cell(ws_sum.cell(row_num, 7), "",                                   COL_DARK)
        _header_cell(ws_sum.cell(row_num, 8), "",                                   COL_DARK)
        ws_sum.row_dimensions[row_num].height = 22

    ws_sum.freeze_panes = ws_sum["A3"]

    # ── Per-Employee Sheets ──────────────────────────────────────
    for uid, udata in month_data.items():
        name      = udata["name"]
        entries   = udata["entries"]
        safe_name = name[:28].replace("/", "-").replace("\\", "-")

        ws_emp = wb.create_sheet(f"👤 {safe_name}")

        # Title
        ws_emp.merge_cells("A1:G1")
        t = ws_emp["A1"]
        t.value     = f"{name}  —  {month_label()}"
        t.font      = Font(bold=True, color=COL_WHITE, name="Arial", size=12)
        t.fill      = PatternFill("solid", start_color=COL_MED)
        t.alignment = Alignment(horizontal="center", vertical="center")
        ws_emp.row_dimensions[1].height = 26

        # Mini stats bar
        by_type = defaultdict(int)
        for e in entries:
            by_type[e["work_type"]] += 1

        ws_emp.merge_cells("A2:G2")
        stats_text = (
            f"Total: {len(entries)}  |  "
            f"📷 Shoot: {by_type.get('Shoot',0)}  |  "
            f"🎬 Edit: {by_type.get('Edit',0)}  |  "
            f"📷+🎬 Both: {by_type.get('Shoot & Edit',0)}  |  "
            f"🔧 Other: {by_type.get('Other',0)}"
        )
        s = ws_emp["A2"]
        s.value     = stats_text
        s.font      = Font(name="Arial", size=10, bold=True, color=COL_DARK)
        s.fill      = PatternFill("solid", start_color=COL_LTBLUE)
        s.alignment = Alignment(horizontal="center", vertical="center")
        ws_emp.row_dimensions[2].height = 20

        # Headers
        for col, h in enumerate(EMP_HEADERS, 1):
            _header_cell(ws_emp.cell(3, col), h)
        _set_col_widths(ws_emp, EMP_WIDTHS)
        ws_emp.row_dimensions[3].height = 26

        # Entries (newest first)
        for i, e in enumerate(reversed(entries), 1):
            r      = i + 3
            alt_bg = COL_GRAY if i % 2 == 0 else COL_WHITE
            wt_bg  = WORK_COLORS.get(e["work_type"], COL_WHITE)

            _data_cell(ws_emp.cell(r, 1), i,                    alt_bg, center=True)
            _data_cell(ws_emp.cell(r, 2), e["date"],            alt_bg, center=True)
            _data_cell(ws_emp.cell(r, 3), e["time"],            alt_bg, center=True)
            _data_cell(ws_emp.cell(r, 4), e["client"],          alt_bg)
            _data_cell(ws_emp.cell(r, 5), e["work_type"],       wt_bg,  center=True)
            _data_cell(ws_emp.cell(r, 6), e["details"],         alt_bg)
            _data_cell(ws_emp.cell(r, 7), e.get("status","Done"), COL_GREEN, center=True)
            ws_emp.row_dimensions[r].height = 20

        ws_emp.freeze_panes = ws_emp["A4"]

    wb.save(EXCEL_FILE)

# ═══════════════════════════════════════════════════════════════
#  KEYBOARDS
# ═══════════════════════════════════════════════════════════════
def client_keyboard():
    buttons, row = [], []
    for c in CLIENTS:
        row.append(InlineKeyboardButton(c, callback_data=f"client:{c}"))
        if len(row) == 2:
            buttons.append(row); row = []
    if row:
        buttons.append(row)
    buttons.append([InlineKeyboardButton("❌ Cancel", callback_data="cancel")])
    return InlineKeyboardMarkup(buttons)

def work_type_keyboard():
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton("📷 Shoot",   callback_data="type:Shoot"),
            InlineKeyboardButton("🎬 Edit",    callback_data="type:Edit"),
        ],
        [
            InlineKeyboardButton("📷+🎬 Both", callback_data="type:Shoot & Edit"),
            InlineKeyboardButton("🔧 Other",   callback_data="type:Other"),
        ],
        [InlineKeyboardButton("⬅️ Back",       callback_data="back:client")],
    ])

def confirm_keyboard():
    return InlineKeyboardMarkup([[
        InlineKeyboardButton("✅ Submit",  callback_data="confirm:yes"),
        InlineKeyboardButton("❌ Cancel", callback_data="confirm:no"),
    ]])

# ═══════════════════════════════════════════════════════════════
#  /start  — registration only (one time)
# ═══════════════════════════════════════════════════════════════
async def cmd_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE) -> int:
    uid = str(update.effective_user.id)

    if is_registered(uid):
        name = get_name(uid)
        await update.message.reply_text(
            f"👋 Hey *{name}*, you're already registered!\n\n"
            f"Use /log whenever you want to log your work.",
            parse_mode="Markdown"
        )
        return ConversationHandler.END

    await update.message.reply_text(
        "👋 Welcome to the *Shoot & Edit Tracker*!\n\n"
        "Please type your *full name* to register.\n"
        "_(You only need to do this once)_",
        parse_mode="Markdown"
    )
    return ASK_NAME

async def receive_name(update: Update, ctx: ContextTypes.DEFAULT_TYPE) -> int:
    name = update.message.text.strip()
    if len(name) < 2:
        await update.message.reply_text("⚠️ Please enter your full name:")
        return ASK_NAME

    uid = str(update.effective_user.id)
    register_user(uid, name)

    await update.message.reply_text(
        f"✅ *Registered as: {name}*\n\n"
        f"You're all set! From now on just use /log to record your work.",
        parse_mode="Markdown"
    )
    return ConversationHandler.END

# ═══════════════════════════════════════════════════════════════
#  /log  — main work logging flow
# ═══════════════════════════════════════════════════════════════
async def cmd_log(update: Update, ctx: ContextTypes.DEFAULT_TYPE) -> int:
    uid = str(update.effective_user.id)

    if not is_registered(uid):
        await update.message.reply_text(
            "⚠️ You're not registered yet.\nPlease use /start first to set your name."
        )
        return ConversationHandler.END

    name = get_name(uid)
    await update.message.reply_text(
        f"📋 *{name}* — Select the client:",
        parse_mode="Markdown",
        reply_markup=client_keyboard()
    )
    return SELECT_CLIENT

async def client_selected(update: Update, ctx: ContextTypes.DEFAULT_TYPE) -> int:
    q = update.callback_query
    await q.answer()

    if q.data == "cancel":
        await q.edit_message_text("❌ Cancelled. Use /log to start again.")
        return ConversationHandler.END

    ctx.user_data["client"] = q.data.split("client:")[1]
    await q.edit_message_text(
        f"✅ Client: *{ctx.user_data['client']}*\n\nSelect work type:",
        parse_mode="Markdown",
        reply_markup=work_type_keyboard()
    )
    return SELECT_WORK_TYPE

async def work_type_selected(update: Update, ctx: ContextTypes.DEFAULT_TYPE) -> int:
    q = update.callback_query
    await q.answer()

    if q.data == "back:client":
        await q.edit_message_text("Select the client:", reply_markup=client_keyboard())
        return SELECT_CLIENT

    ctx.user_data["work_type"] = q.data.split("type:")[1]
    await q.edit_message_text(
        f"✅ Client: *{ctx.user_data['client']}*\n"
        f"✅ Work: *{ctx.user_data['work_type']}*\n\n"
        f"📝 Type a short description:\n"
        f"_e.g. '120 photos', 'Wedding reel 3 min', '50 product shots'_",
        parse_mode="Markdown"
    )
    return ENTER_DETAILS

async def details_entered(update: Update, ctx: ContextTypes.DEFAULT_TYPE) -> int:
    uid     = str(update.effective_user.id)
    name    = get_name(uid)
    details = update.message.text.strip()
    ctx.user_data["details"] = details

    await update.message.reply_text(
        f"📋 *Review before submitting:*\n\n"
        f"👤 *Employee:* {name}\n"
        f"📅 *Date:* {datetime.now().strftime('%d %b %Y, %H:%M')}\n"
        f"🏢 *Client:* {ctx.user_data['client']}\n"
        f"🔧 *Work:* {ctx.user_data['work_type']}\n"
        f"📝 *Details:* _{details}_\n"
        f"✔️ *Status:* Done\n\n"
        f"Confirm?",
        parse_mode="Markdown",
        reply_markup=confirm_keyboard()
    )
    return CONFIRM

async def confirm_entry(update: Update, ctx: ContextTypes.DEFAULT_TYPE) -> int:
    q = update.callback_query
    await q.answer()

    if q.data == "confirm:no":
        await q.edit_message_text("❌ Entry cancelled. Use /log to try again.")
        ctx.user_data.clear()
        return ConversationHandler.END

    uid  = str(update.effective_user.id)
    name = get_name(uid)

    add_entry(
        uid       = uid,
        name      = name,
        client    = ctx.user_data["client"],
        work_type = ctx.user_data["work_type"],
        details   = ctx.user_data["details"]
    )

    await q.edit_message_text(
        f"✅ *Work logged for {name}!*\n\n"
        f"📊 Excel file updated live.\n"
        f"Use /log to add another entry.\n"
        f"Use /mystats to see your month.",
        parse_mode="Markdown"
    )
    ctx.user_data.clear()
    return ConversationHandler.END

async def cancel_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE) -> int:
    ctx.user_data.clear()
    await update.message.reply_text("❌ Cancelled. Use /log to start again.")
    return ConversationHandler.END

# ═══════════════════════════════════════════════════════════════
#  /mystats  — personal summary
# ═══════════════════════════════════════════════════════════════
async def cmd_mystats(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = str(update.effective_user.id)
    if not is_registered(uid):
        await update.message.reply_text("⚠️ Not registered. Use /start first.")
        return

    name = get_name(uid)
    data = load_data()
    m    = month_key()

    if m not in data or uid not in data[m]:
        await update.message.reply_text(
            f"📊 No entries for *{name}* in *{month_label()}*.\nUse /log to add one!",
            parse_mode="Markdown"
        )
        return

    entries   = data[m][uid]["entries"]
    by_client = defaultdict(list)
    by_type   = defaultdict(int)
    for e in entries:
        by_client[e["client"]].append(e)
        by_type[e["work_type"]] += 1

    lines = [
        f"📊 *{name} — {month_label()}*\n",
        f"Total entries: *{len(entries)}*",
        f"📷 Shoot: *{by_type.get('Shoot',0)}*  |  🎬 Edit: *{by_type.get('Edit',0)}*  |  "
        f"📷+🎬 Both: *{by_type.get('Shoot & Edit',0)}*  |  🔧 Other: *{by_type.get('Other',0)}*\n"
    ]
    for client, ces in by_client.items():
        lines.append(f"\n🏢 *{client}* ({len(ces)})")
        for e in ces[-5:]:   # show last 5 per client
            lines.append(f"  • {e['date']} {e['time']} — {e['work_type']} — _{e['details']}_")
        if len(ces) > 5:
            lines.append(f"  _...and {len(ces)-5} more_")

    await update.message.reply_text("\n".join(lines), parse_mode="Markdown")

# ═══════════════════════════════════════════════════════════════
#  /teamstats  — manager view
# ═══════════════════════════════════════════════════════════════
async def cmd_teamstats(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    args = ctx.args
    if args:
        try:
            m     = args[0]
            label = datetime.strptime(m, "%Y-%m").strftime("%B %Y")
        except ValueError:
            await update.message.reply_text("❌ Use: /teamstats 2026-03")
            return
    else:
        m     = month_key()
        label = month_label()

    data = load_data()
    if m not in data or not data[m]:
        await update.message.reply_text(f"📊 No data for *{label}*.", parse_mode="Markdown")
        return

    lines = [f"📊 *Team — {label}*\n"]
    for uid, udata in data[m].items():
        entries  = udata["entries"]
        by_type  = defaultdict(int)
        clients  = set()
        for e in entries:
            by_type[e["work_type"]] += 1
            clients.add(e["client"])
        lines.append(f"👤 *{udata['name']}* — {len(entries)} entries")
        lines.append(
            f"  📷{by_type.get('Shoot',0)} 🎬{by_type.get('Edit',0)} "
            f"📷+🎬{by_type.get('Shoot & Edit',0)} 🔧{by_type.get('Other',0)}"
        )
        lines.append(f"  Clients: {', '.join(sorted(clients))}\n")

    await update.message.reply_text("\n".join(lines), parse_mode="Markdown")

# ═══════════════════════════════════════════════════════════════
#  /getexcel  — send the Excel file directly in Telegram
# ═══════════════════════════════════════════════════════════════
async def cmd_getexcel(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if not os.path.exists(EXCEL_FILE):
        rebuild_excel()
    await update.message.reply_document(
        document=open(EXCEL_FILE, "rb"),
        filename=f"tracker_{month_key()}.xlsx",
        caption=f"📊 Live tracker — {month_label()}"
    )

# ═══════════════════════════════════════════════════════════════
#  /rename  — update name
# ═══════════════════════════════════════════════════════════════
async def cmd_rename(update: Update, ctx: ContextTypes.DEFAULT_TYPE) -> int:
    uid     = str(update.effective_user.id)
    current = get_name(uid) or "Not set"
    await update.message.reply_text(
        f"Current name: *{current}*\nType your new name:",
        parse_mode="Markdown"
    )
    return ASK_NAME

async def rename_receive(update: Update, ctx: ContextTypes.DEFAULT_TYPE) -> int:
    name = update.message.text.strip()
    if len(name) < 2:
        await update.message.reply_text("⚠️ Too short. Enter your full name:")
        return ASK_NAME
    register_user(str(update.effective_user.id), name)
    await update.message.reply_text(f"✅ Name updated to *{name}*.", parse_mode="Markdown")
    return ConversationHandler.END

# ═══════════════════════════════════════════════════════════════
#  /help
# ═══════════════════════════════════════════════════════════════
async def cmd_help(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "🤖 *Shoot & Edit Tracker*\n\n"
        "/start — Register your name _(first time only)_\n"
        "/log — Log a shoot or edit entry\n"
        "/mystats — Your entries this month\n"
        "/teamstats — Full team this month\n"
        "/teamstats 2026-03 — Team stats for any month\n"
        "/getexcel — Download the live Excel file\n"
        "/rename — Update your registered name\n"
        "/help — This help message",
        parse_mode="Markdown"
    )

# ═══════════════════════════════════════════════════════════════
#  MAIN
# ═══════════════════════════════════════════════════════════════
def main():
    app = Application.builder().token(BOT_TOKEN).build()

    # /start → name registration (first time only)
    start_conv = ConversationHandler(
        entry_points=[CommandHandler("start", cmd_start)],
        states={
            ASK_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, receive_name)],
        },
        fallbacks=[CommandHandler("cancel", cancel_handler)],
    )

    # /log → full work logging flow
    log_conv = ConversationHandler(
        entry_points=[CommandHandler("log", cmd_log)],
        states={
            SELECT_CLIENT:   [CallbackQueryHandler(client_selected)],
            SELECT_WORK_TYPE:[CallbackQueryHandler(work_type_selected)],
            ENTER_DETAILS:   [MessageHandler(filters.TEXT & ~filters.COMMAND, details_entered)],
            CONFIRM:         [CallbackQueryHandler(confirm_entry)],
        },
        fallbacks=[CommandHandler("cancel", cancel_handler)],
    )

    # /rename → update name
    rename_conv = ConversationHandler(
        entry_points=[CommandHandler("rename", cmd_rename)],
        states={
            ASK_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, rename_receive)],
        },
        fallbacks=[CommandHandler("cancel", cancel_handler)],
    )

    app.add_handler(start_conv)
    app.add_handler(log_conv)
    app.add_handler(rename_conv)
    app.add_handler(CommandHandler("mystats",   cmd_mystats))
    app.add_handler(CommandHandler("teamstats", cmd_teamstats))
    app.add_handler(CommandHandler("getexcel",  cmd_getexcel))
    app.add_handler(CommandHandler("help",      cmd_help))

    print("🤖 Shoot & Edit Tracker Bot running...")
    print(f"📊 Excel file: {EXCEL_FILE}")
    app.run_polling()

if __name__ == "__main__":
    main()
