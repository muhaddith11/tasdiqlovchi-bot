from flask import Flask, request, jsonify
import requests as req_lib
import json
import os
import psycopg2
import html as html_mod
import openpyxl
import io
import datetime
import time
import pytz

app = Flask(__name__)

BOT_TOKEN   = os.environ.get('BOT_TOKEN', '')
ADMIN_ID    = int(os.environ.get('ADMIN_ID', '807823872'))
GROUP_ID    = int(os.environ.get('GROUP_ID', '-1002449545348'))
# 50% xabarnomalari va "50% dan o'tganlar" tugmasi — eski ID
SPECIAL_ID  = int(os.environ.get('SPECIAL_ID', '807823872'))
# Xonadon kuzatuvi (sotildi/qaytarildi/egasi) — alohida ID
WATCH_ID    = int(os.environ.get('WATCH_ID', '8042807902'))
DATABASE_URL = os.environ.get('DATABASE_URL', '')
ONEDRIVE_URL = os.environ.get('ONEDRIVE_URL',
    'https://1drv.ms/x/c/0434e9c0edef097b/IQASHiM8IYUQSZNJNl0nojFBAcv7R4dXvdm4vdX1NQN-AJw?e=38Ffl7&download=1')
TASHKENT_TZ      = pytz.timezone('Asia/Tashkent')
ALLOWED_COMMANDS = ['/kirim', '/chiqim']


# ─── Telegram API (raw HTTP, no async) ───────────────────────────────────────

def tg(method, **kwargs):
    url = f"https://api.telegram.org/bot{BOT_TOKEN}/{method}"
    r = req_lib.post(url, json=kwargs, timeout=10)
    return r.json()

def send_message(chat_id, text, parse_mode=None, reply_markup=None):
    p = {'chat_id': chat_id, 'text': text}
    if parse_mode:   p['parse_mode'] = parse_mode
    if reply_markup: p['reply_markup'] = reply_markup
    return tg('sendMessage', **p)

def send_photo(chat_id, photo, caption='', reply_markup=None):
    p = {'chat_id': chat_id, 'photo': photo, 'caption': caption}
    if reply_markup: p['reply_markup'] = reply_markup
    return tg('sendPhoto', **p)

def send_video(chat_id, video, caption='', reply_markup=None):
    p = {'chat_id': chat_id, 'video': video, 'caption': caption}
    if reply_markup: p['reply_markup'] = reply_markup
    return tg('sendVideo', **p)

def send_document(chat_id, document, caption='', reply_markup=None):
    p = {'chat_id': chat_id, 'document': document, 'caption': caption}
    if reply_markup: p['reply_markup'] = reply_markup
    return tg('sendDocument', **p)

def answer_callback(callback_id):
    tg('answerCallbackQuery', callback_query_id=callback_id)

def edit_message_text(chat_id, message_id, text):
    try:
        tg('editMessageText', chat_id=chat_id, message_id=message_id, text=text)
    except Exception:
        pass

def edit_message_caption(chat_id, message_id, caption):
    try:
        tg('editMessageCaption', chat_id=chat_id, message_id=message_id, caption=caption)
    except Exception:
        pass


# ─── Database ─────────────────────────────────────────────────────────────────

def get_db():
    return psycopg2.connect(DATABASE_URL)

def ensure_table():
    try:
        conn = get_db()
        cur = conn.cursor()
        cur.execute('''CREATE TABLE IF NOT EXISTS pending (
            key TEXT PRIMARY KEY,
            sender_name TEXT, username TEXT, chat_id BIGINT,
            msg_type TEXT, msg_text TEXT, file_id TEXT, caption TEXT,
            created_at TIMESTAMP DEFAULT NOW()
        )''')
        conn.commit(); cur.close(); conn.close()
    except Exception as e:
        print(f"DB init error: {e}")

def db_save(key, sender_name, username, chat_id, msg_type, msg_text, file_id, caption):
    conn = get_db(); cur = conn.cursor()
    cur.execute('''INSERT INTO pending
        (key,sender_name,username,chat_id,msg_type,msg_text,file_id,caption)
        VALUES (%s,%s,%s,%s,%s,%s,%s,%s) ON CONFLICT (key) DO NOTHING''',
        (key, sender_name, username, chat_id, msg_type, msg_text, file_id, caption))
    conn.commit(); cur.close(); conn.close()

def db_get(key):
    conn = get_db(); cur = conn.cursor()
    cur.execute('SELECT sender_name,username,chat_id,msg_type,msg_text,file_id,caption FROM pending WHERE key=%s', (key,))
    row = cur.fetchone(); cur.close(); conn.close()
    return row

def db_delete(key):
    conn = get_db(); cur = conn.cursor()
    cur.execute('DELETE FROM pending WHERE key=%s', (key,))
    conn.commit(); cur.close(); conn.close()


# ─── Xonadon holati kuzatuvi (sotildi / qaytarildi / egasi o'zgardi) ───────────

def ensure_apt_table():
    conn = get_db(); cur = conn.cursor()
    cur.execute('''CREATE TABLE IF NOT EXISTS apt_state (
        key TEXT PRIMARY KEY,
        holati TEXT, fio TEXT,
        updated_at TIMESTAMP DEFAULT NOW()
    )''')
    conn.commit(); cur.close(); conn.close()

def apt_load_all():
    conn = get_db(); cur = conn.cursor()
    cur.execute('SELECT key, holati, fio FROM apt_state')
    rows = cur.fetchall(); cur.close(); conn.close()
    return {k: {'holati': h or '', 'fio': f or ''} for k, h, f in rows}

def apt_save_all(items):
    """items: dict key -> {holati, fio}. Hammasini yangilaydi (upsert)."""
    conn = get_db(); cur = conn.cursor()
    for k, v in items.items():
        cur.execute('''INSERT INTO apt_state (key, holati, fio, updated_at)
            VALUES (%s,%s,%s,NOW())
            ON CONFLICT (key) DO UPDATE SET holati=EXCLUDED.holati, fio=EXCLUDED.fio, updated_at=NOW()''',
            (k, v['holati'], v['fio']))
    conn.commit(); cur.close(); conn.close()


def scan_apartments():
    """Har bir xonadonning joriy holatini qaytaradi.
       key = sheet|dom|etaj|kv ;  value = {holati, fio, sheet, dom, etaj, kv}"""
    wb = excel_yukla()
    sheets = ['Салом сити-1', 'Салом сити-2', 'МЖК-1', 'МЖК-2']
    out = {}
    for sn in sheets:
        ws = wb[sn]
        for row in ws.iter_rows(min_row=7, values_only=True):
            if len(row) < 6:
                continue
            holati = row[1]; kv = row[2]; dom = row[3]; etaj = row[4]; fio = row[5]
            # Xonadon sarlavha qatori: holati matn + kv raqam + dom bor
            if isinstance(holati, str) and holati.strip() and isinstance(kv, int) and dom is not None:
                key = f"{sn}|{dom}|{etaj}|{kv}"
                out[key] = {
                    'holati': holati.strip(),
                    'fio': fio.strip() if isinstance(fio, str) and fio.strip() else '',
                    'sheet': sn, 'dom': dom, 'etaj': etaj, 'kv': kv
                }
    return out


def watch_apartments():
    """Oldingi holat bilan solishtiradi, o'zgarishlarni WATCH_ID ga yuboradi."""
    ensure_apt_table()
    current = scan_apartments()
    previous = apt_load_all()

    # Birinchi marta — faqat bazani to'ldiramiz, spam yubormaymiz
    if not previous:
        apt_save_all(current)
        send_message(WATCH_ID, f"✅ Xonadon kuzatuvi yoqildi. {len(current)} ta xonadon holati saqlandi.\nBundan buyon sotildi/qaytarildi/egasi o'zgarsa xabar beraman.")
        return "init", len(current)

    alerts = []
    for key, cur in current.items():
        prev = previous.get(key)
        if prev is None:
            continue  # yangi qo'shilgan qator — e'tibor bermaymiz
        loc = f"🏢 {cur['sheet']}\n🏠 {cur['dom']}-дом, {cur['etaj']}-этаж, {cur['kv']}-кв"
        # Egasi o'zgarishi
        if prev['fio'] != cur['fio']:
            if not prev['fio'] and cur['fio']:
                alerts.append(f"🟢 <b>Xonadon SOTILDI</b>\n{loc}\n👤 Yangi egasi: {html_mod.escape(cur['fio'])}")
            elif prev['fio'] and not cur['fio']:
                alerts.append(f"🔴 <b>Xonadon QAYTARILDI</b>\n{loc}\n👤 Oldingi egasi: {html_mod.escape(prev['fio'])}")
            else:
                alerts.append(f"🔄 <b>Egasi O'ZGARDI</b>\n{loc}\n👤 {html_mod.escape(prev['fio'])} → {html_mod.escape(cur['fio'])}")
        # Holati o'zgarishi (fio o'zgarmagan bo'lsa ham)
        elif prev['holati'] != cur['holati']:
            alerts.append(f"✏️ <b>Holati o'zgardi</b>\n{loc}\n📋 {html_mod.escape(prev['holati'])} → {html_mod.escape(cur['holati'])}")

    for a in alerts:
        send_message(WATCH_ID, a, parse_mode='HTML')

    apt_save_all(current)
    return "ok", len(alerts)


# ─── Excel ────────────────────────────────────────────────────────────────────

_excel_cache = {'ts': 0, 'bytes': None}

def excel_yukla():
    # Bir so'rov ichida (masalan cron: hisobot+tushum+50%) qayta-qayta yuklamaslik uchun
    # yuklab olingan baytlarni 120 soniya keshlaymiz — faqat sekin OneDrive yuklashni tejaydi.
    now = time.time()
    if _excel_cache['bytes'] is not None and (now - _excel_cache['ts']) < 120:
        return openpyxl.load_workbook(io.BytesIO(_excel_cache['bytes']), data_only=True, read_only=True)
    url = ONEDRIVE_URL + f"&nocache={int(now)}"
    r = req_lib.get(url, timeout=30, headers={"Cache-Control": "no-cache"})
    _excel_cache['bytes'] = r.content
    _excel_cache['ts'] = now
    return openpyxl.load_workbook(io.BytesIO(r.content), data_only=True, read_only=True)

def get_kunlik_tushum(target_date=None):
    try:
        wb = excel_yukla()
        today = target_date or datetime.datetime.now(TASHKENT_TZ).date()
        sheets = ['Салом сити-1', 'Салом сити-2', 'МЖК-1', 'МЖК-2']
        results = {}
        for sn in sheets:
            ws = wb[sn]; total = 0
            for row in ws.iter_rows(values_only=True):
                dc = row[9] if len(row) > 9 else None
                ac = row[10] if len(row) > 10 else None
                if isinstance(dc, datetime.datetime) and dc.date() == today:
                    total += (ac or 0)
            results[sn] = total
        jami = sum(results.values())
        text = f"📊 Кунлик тушум\n📅 Сана: {today.strftime('%d.%m.%Y')}\n{'─'*30}\n"
        for name, val in results.items():
            text += f"▪️ {name:<18} {val:>10,.0f}\n"
        text += f"{'─'*30}\n💰 Жами:               {jami:>10,.0f}"
        return text
    except Exception as e:
        return f"❌ Xatolik: {e}"

def scan_today(target_date=None):
    """Bugungi to'lovlarni strukturali qaytaradi. Har bir to'lovga:
       - crossed_50: shu to'lov bilan jami to'lov 50% dan ENDI o'tdimi
       - cum_after: shu to'lovdan keyingi jami to'lov summasi"""
    wb = excel_yukla()
    today = target_date or datetime.datetime.now(TASHKENT_TZ).date()
    sheets = ['Салом сити-1', 'Салом сити-2', 'МЖК-1', 'МЖК-2']
    out = []
    for sn in sheets:
        ws = wb[sn]
        cur_apt = None; payments = []; pay_count = 0; last_date = None; cum = 0.0
        for row in ws.iter_rows(min_row=7, values_only=True):
            if len(row) < 11: continue
            fio = row[5]
            if fio and isinstance(fio, str) and fio.strip() and fio.strip() != 'фио':
                cur_apt = {'fio': fio.strip(), 'kv': row[2], 'dom': row[3],
                           'etaj': row[4], 'shartnoma': row[9], 'tulangan': row[10], 'qarz': row[11],
                           'foiz': row[12] if len(row) > 12 else None}
                pay_count = 0; last_date = None; cum = 0.0
            if cur_apt:
                dv = row[9]; am = row[10]
                if isinstance(dv, datetime.datetime) and am:
                    pay_count += 1
                    before = cum; after = cum + am; cum = after
                    if dv.date() == today:
                        sh = cur_apt['shartnoma']
                        crossed = isinstance(sh, (int, float)) and sh > 0 and before < 0.5 * sh <= after
                        payments.append({**cur_apt, 'berdi': am, 'toliq_son': pay_count,
                                         'oldingi': last_date, 'crossed_50': crossed, 'cum_after': after})
                    else:
                        last_date = dv.date()
        out.append((sn, payments))
    return today, out


def get_bugungi_tulumlar(target_date=None):
    try:
        today, out = scan_today(target_date)
        messages = []
        for sn, payments in out:
            if not payments:
                continue
            text = f"🏢 {sn} — {today.strftime('%d.%m.%Y')}\n{'─'*30}\n\n"
            for i, p in enumerate(payments, 1):
                foiz = p['foiz']
                foiz_str = f"{foiz*100:.0f}%" if isinstance(foiz, float) else "—"
                old_str = p['oldingi'].strftime("%d.%m.%Y") if p['oldingi'] else "birinchi to'lov"
                shartnoma = p['shartnoma']
                shartnoma_str = f"${shartnoma:,.0f}" if isinstance(shartnoma, (int, float)) else "—"
                belgi = "   🎉 <b>50% dan o'tti!</b>\n" if p.get('crossed_50') else ""
                text += (
                    f"{i}. 👤 {html_mod.escape(str(p['fio']))}\n"
                    f"   🏠 {html_mod.escape(str(p['dom']))}-дом, "
                    f"{html_mod.escape(str(p['etaj']))}-этаж, "
                    f"{html_mod.escape(str(p['kv']))}-кв\n"
                    f"   🔢 {p['toliq_son']}-chi to'lov\n"
                    f"   📅 Oldingi to'lov: {old_str}\n"
                    f"   📄 Shartnoma summasi: {shartnoma_str}\n"
                    f"   💵 <b>Bugun berdi:   ${p['berdi']:,.0f}</b>\n"
                    f"   ✅ Jami to'lagan: ${p['tulangan']:,.0f}\n"
                    f"   ❌ Qolgan qarz:   ${p['qarz']:,.0f}\n"
                    f"   📊 Foizda: {foiz_str}\n"
                    f"{belgi}\n"
                )
            text += f"{'─'*30}\nJami: {len(payments)} ta to'lov"
            messages.append(text)
        return messages if messages else ["📭 Bugun hech qanday to'lov kiritilmagan"]
    except Exception as e:
        return [f"❌ Xatolik: {e}"]


def get_50_alerts(target_date=None):
    """Bugun 50% dan ENDI o'tgan mijozlar uchun alohida xabarlar (faqat SPECIAL_ID uchun)."""
    try:
        today, out = scan_today(target_date)
        alerts = []
        for sn, payments in out:
            for p in payments:
                if not p.get('crossed_50'):
                    continue
                sh = p['shartnoma']
                pct = (p['cum_after'] / sh * 100) if isinstance(sh, (int, float)) and sh else 0
                alerts.append(
                    f"🎉 <b>50% dan o'tti!</b>\n"
                    f"🏢 {sn}\n"
                    f"👤 {html_mod.escape(str(p['fio']))}\n"
                    f"🏠 {html_mod.escape(str(p['dom']))}-дом, "
                    f"{html_mod.escape(str(p['etaj']))}-этаж, "
                    f"{html_mod.escape(str(p['kv']))}-кв\n"
                    f"📄 Shartnoma: ${sh:,.0f}\n"
                    f"💵 Bugun berdi: ${p['berdi']:,.0f}\n"
                    f"✅ Jami to'lagan: ${p['tulangan']:,.0f}\n"
                    f"📊 Hozir: {pct:.0f}%"
                )
        return alerts
    except Exception as e:
        print(f"50 alert xatosi: {e}")
        return []


def get_all_50_percent():
    """Barcha varaqlardan 50% va undan yuqori to'lagan mijozlar ro'yxati."""
    try:
        wb = excel_yukla()
        sheets = ['Салом сити-1', 'Салом сити-2', 'МЖК-1', 'МЖК-2']
        messages = []
        for sn in sheets:
            ws = wb[sn]
            rows_out = []
            for row in ws.iter_rows(min_row=7, values_only=True):
                if len(row) < 13: continue
                fio = row[5]
                if fio and isinstance(fio, str) and fio.strip() and fio.strip() != 'фио':
                    foiz = row[12]
                    if isinstance(foiz, (int, float)) and foiz >= 0.5:
                        rows_out.append({'fio': fio.strip(), 'kv': row[2], 'dom': row[3],
                                         'etaj': row[4], 'shartnoma': row[9],
                                         'tulangan': row[10], 'qarz': row[11], 'foiz': foiz})
            if not rows_out:
                continue
            rows_out.sort(key=lambda x: x['foiz'], reverse=True)
            header = f"🏢 {sn} — 50% dan o'tganlar ({len(rows_out)} ta)\n{'─'*30}\n\n"
            text = header
            for i, p in enumerate(rows_out, 1):
                sh = p['shartnoma']
                sh_str = f"${sh:,.0f}" if isinstance(sh, (int, float)) else "—"
                block = (
                    f"{i}. 👤 {html_mod.escape(str(p['fio']))}\n"
                    f"   🏠 {html_mod.escape(str(p['dom']))}-дом, "
                    f"{html_mod.escape(str(p['etaj']))}-этаж, "
                    f"{html_mod.escape(str(p['kv']))}-кв\n"
                    f"   📄 Shartnoma: {sh_str}\n"
                    f"   ✅ To'lagan: ${p['tulangan']:,.0f}\n"
                    f"   ❌ Qarz: ${p['qarz']:,.0f}\n"
                    f"   📊 Foizda: {p['foiz']*100:.0f}%\n\n"
                )
                if len(text) + len(block) > 3800:
                    messages.append(text)
                    text = ""
                text += block
            if text.strip():
                messages.append(text)
        return messages if messages else ["📭 50% dan o'tgan mijoz yo'q"]
    except Exception as e:
        return [f"❌ Xatolik: {e}"]


# ─── Update handlers ──────────────────────────────────────────────────────────

def handle_message(msg):
    chat_type = msg.get('chat', {}).get('type', '')
    text = msg.get('text') or msg.get('caption') or ''
    chat_id = msg['chat']['id']
    msg_id = msg['message_id']

    # /hisobot — guruh yoki shaxsiy. Sana kiritsa: /hisobot 18.09.2026
    if text.startswith('/hisobot'):
        parts = text.split()
        target_date = None
        if len(parts) > 1:
            try:
                target_date = datetime.datetime.strptime(parts[1], "%d.%m.%Y").date()
            except ValueError:
                send_message(chat_id, "❌ Sana formati xato. Namuna: /hisobot 18.09.2026")
                return
        send_message(chat_id, "⏳ Hisobot tayyorlanmoqda...")
        for m in get_bugungi_tulumlar(target_date):
            send_message(chat_id, m, parse_mode='HTML')
        send_message(chat_id, get_kunlik_tushum(target_date))
        # Faqat SPECIAL_ID uchun: 50% dan o'tganlar xabari + tugma
        if chat_id == SPECIAL_ID:
            for a in get_50_alerts(target_date):
                send_message(chat_id, a, parse_mode='HTML')
            btn = {'inline_keyboard': [[
                {'text': "📊 50% dan o'tganlar ro'yxati", 'callback_data': 'list50'}
            ]]}
            send_message(chat_id, "👇 Barcha 50% dan o'tgan mijozlar ro'yxatini olish:", reply_markup=btn)
        return

    # /chatid
    if text.startswith('/chatid'):
        send_message(chat_id, f"Chat ID: `{chat_id}`", parse_mode='Markdown')
        return

    # /kirim yoki /chiqim — faqat guruhda
    if chat_type not in ('group', 'supergroup'):
        return
    if not any(text.startswith(cmd) for cmd in ALLOWED_COMMANDS):
        return

    sender = msg.get('from', {})
    sender_name = f"{sender.get('first_name','')} {sender.get('last_name','')}" .strip()
    username = f"@{sender['username']}" if sender.get('username') else "username yo'q"
    key = f"{chat_id}_{msg_id}"

    ensure_table()

    photo = msg.get('photo')
    video = msg.get('video')
    document = msg.get('document')

    if msg.get('text'):
        msg_type, msg_text, file_id, cap = 'text', msg['text'], None, None
    elif photo:
        msg_type, msg_text, file_id, cap = 'photo', None, photo[-1]['file_id'], msg.get('caption','')
    elif video:
        msg_type, msg_text, file_id, cap = 'video', None, video['file_id'], msg.get('caption','')
    elif document:
        msg_type, msg_text, file_id, cap = 'document', None, document['file_id'], msg.get('caption','')
    else:
        return

    db_save(key, sender_name, username, chat_id, msg_type, msg_text, file_id, cap)

    keyboard = {'inline_keyboard': [[
        {'text': '✅ Tasdiqlash', 'callback_data': f'approve_{key}'},
        {'text': '❌ Rad etish',  'callback_data': f'reject_{key}'}
    ]]}
    footer = f"\n\n👤 Yuboruvchi: {sender_name}\n📱 Username: {username}"

    if msg_type == 'text':
        send_message(ADMIN_ID, msg_text + footer, reply_markup=keyboard)
    elif msg_type == 'photo':
        send_photo(ADMIN_ID, file_id, caption=(cap or '')+footer, reply_markup=keyboard)
    elif msg_type == 'video':
        send_video(ADMIN_ID, file_id, caption=(cap or '')+footer, reply_markup=keyboard)
    elif msg_type == 'document':
        send_document(ADMIN_ID, file_id, caption=(cap or '')+footer, reply_markup=keyboard)


def handle_callback(cq):
    answer_callback(cq['id'])
    data = cq.get('data', '')
    cb_chat_id = cq.get('message', {}).get('chat', {}).get('id')

    # 50% dan o'tganlar ro'yxati tugmasi — faqat SPECIAL_ID uchun
    if data == 'list50':
        if cb_chat_id == SPECIAL_ID:
            send_message(cb_chat_id, "⏳ Ro'yxat tayyorlanmoqda...")
            for m in get_all_50_percent():
                send_message(cb_chat_id, m, parse_mode='HTML')
        return

    parts = data.split('_', 1)
    if len(parts) != 2:
        return
    action, key = parts

    row = db_get(key)
    if not row:
        orig_msg = cq.get('message', {})
        old_text = orig_msg.get('text') or orig_msg.get('caption') or ''
        if orig_msg.get('text'):
            edit_message_text(orig_msg['chat']['id'], orig_msg['message_id'],
                              old_text + "\n\n(allaqachon ko'rib chiqilgan)")
        return

    sender_name, username, chat_id, msg_type, msg_text, file_id, caption = row
    db_delete(key)

    status = "✅ Boshliq tasdiqladi" if action == "approve" else "❌ Boshliq rad etdi"
    footer = f"\n\n👤 Yuboruvchi: {sender_name}\n📱 Username: {username}\n\n{status}"

    if msg_type == 'text':
        send_message(chat_id, msg_text + footer)
    elif msg_type == 'photo':
        send_photo(chat_id, file_id, caption=(caption or '')+footer)
    elif msg_type == 'video':
        send_video(chat_id, file_id, caption=(caption or '')+footer)
    elif msg_type == 'document':
        send_document(chat_id, file_id, caption=(caption or '')+footer)

    orig_msg = cq.get('message', {})
    old_text = orig_msg.get('text') or orig_msg.get('caption') or ''
    new_text = old_text + f"\n\n{status}"
    if orig_msg.get('text'):
        edit_message_text(orig_msg['chat']['id'], orig_msg['message_id'], new_text)
    elif orig_msg.get('caption') is not None:
        edit_message_caption(orig_msg['chat']['id'], orig_msg['message_id'], new_text)


# ─── Routes ───────────────────────────────────────────────────────────────────

@app.route('/api/webhook', methods=['POST'])
def webhook():
    try:
        update = request.get_json(force=True, silent=True) or {}
        if 'message' in update:
            handle_message(update['message'])
        elif 'callback_query' in update:
            handle_callback(update['callback_query'])
    except Exception as e:
        print(f"Webhook error: {e}")
    return jsonify({"ok": True})


@app.route('/api/cron', methods=['GET'])
def cron():
    # Ma'lumotni bir marta tayyorlaymiz
    try:
        tulumlar = get_bugungi_tulumlar()
    except Exception as e:
        print(f"Cron tulumlar error: {e}")
        tulumlar = [f"❌ Hisobot xatosi: {e}"]
    try:
        tushum = get_kunlik_tushum()
    except Exception as e:
        print(f"Cron tushum error: {e}")
        tushum = f"❌ Tushum xatosi: {e}"

    # Har bir qabul qiluvchi ALOHIDA try ichida — biri yiqilsa ikkinchisi baribir oladi.
    # Guruh BIRINCHI (eng muhim).
    for chat_id in [GROUP_ID, ADMIN_ID]:
        try:
            for m in tulumlar:
                send_message(chat_id, m, parse_mode='HTML')
            send_message(chat_id, tushum)
        except Exception as e:
            print(f"Cron send error to {chat_id}: {e}")

    # Faqat SPECIAL_ID ga: bugun 50% dan o'tganlar xabari (alohida, cronni buzmasin)
    try:
        for a in get_50_alerts():
            send_message(SPECIAL_ID, a, parse_mode='HTML')
    except Exception as e:
        print(f"Cron 50% error: {e}")

    return jsonify({"ok": True})


@app.route('/api/watch', methods=['GET'])
def watch():
    """Xonadon holati o'zgarishlarini tekshiradi (sotildi/qaytarildi/egasi).
       cron-job.org har 30 daqiqada chaqiradi. Faqat WATCH_ID ga xabar."""
    try:
        status, n = watch_apartments()
        return jsonify({"ok": True, "status": status, "count": n})
    except Exception as e:
        print(f"Watch error: {e}")
        return jsonify({"ok": False, "error": str(e)})


@app.route('/api/check', methods=['GET'])
def check():
    """Vercel dagi token va sozlamalarni tekshirish"""
    result = {}
    result['token_last4'] = BOT_TOKEN[-4:] if BOT_TOKEN else 'YO\'Q'
    result['admin_id'] = ADMIN_ID
    result['group_id'] = GROUP_ID
    result['db_set'] = bool(DATABASE_URL)
    try:
        me = tg('getMe')
        result['bot'] = me.get('result', {}).get('username', me)
    except Exception as e:
        result['bot'] = f"xato: {e}"
    return jsonify(result)


@app.route('/', methods=['GET'])
def index():
    return jsonify({"status": "running"})
