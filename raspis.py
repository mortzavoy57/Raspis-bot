import asyncio
import io
import yadisk
#import os
import re
import zipfile

import openpyxl
from telebot.async_telebot import AsyncTeleBot
from telebot import types

# ========================== НАСТРОЙКИ ============================
BOT_TOKEN = "9211095208:AAHysK7HdR47G4ksxq42WFKCCFMgjBqvBXg"
GROUP = "3619/1"
PUBLIC_KEY = "https://disk.yandex.ru/d/C37vQIFfpk5lag"
FILE_NAME = "Расписание  СП №3 на 1 семестр 2026-2027 с 30.11.2026.xlsx"
LOCAL_PATH = "daily.xlsx"
IS_FORWARDING = False
ACTIVE_CHATS = set()
# ==================================================================

ALLOWED_BORDER_STYLES = {
    'mediumDashDotDot', 'dashed', 'thin', 'dotted', 'mediumDashed',
    'slantDashDot', 'medium', 'dashDot', 'hair', 'thick',
    'dashDotDot', 'double', 'mediumDashDot',
}

WEEKDAYS_RU = ['Понедельник', 'Вторник', 'Среда', 'Четверг',
               'Пятница', 'Суббота', 'Воскресенье']

Creator = 6688968907

with yadisk.Client() as client:
        dl_link = client.get_public_download_link(PUBLIC_KEY, path=f"/{FILE_NAME}")

        client.download_by_link(dl_link, LOCAL_PATH, overwrite=True)
        print("Файл скачан:", LOCAL_PATH)

DAYS = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница"]

# --- 1. ФУНКЦИЯ ДЛЯ СОЗДАНИЯ КЛАВИАТУРЫ ---
def get_main_keyboard():
    markup = types.ReplyKeyboardMarkup(resize_keyboard=True, is_persistent=True)
    
    # Создаем 5 кнопок
    btn_mon = types.KeyboardButton("Понедельник")
    btn_tue = types.KeyboardButton("Вторник")
    btn_wed = types.KeyboardButton("Среда")
    btn_thu = types.KeyboardButton("Четверг")
    btn_fri = types.KeyboardButton("Пятница")
    
    btn_obrat = types.KeyboardButton("Написать админу")
    btn_cancel = types.KeyboardButton("Отмена")

    # Добавляем в 2 ряда: (Пн, Вт, Ср) и (Чт, Пт)
    markup.row(btn_mon, btn_tue, btn_wed)
    markup.row(btn_thu, btn_fri)
    markup.row(btn_obrat, btn_cancel)
    
    return markup

# -------------------- чтение xlsx (как раньше) --------------------

def load_workbook_safe(path):
    """Открывает xlsx с битыми стилями, пропатчив styles.xml на лету."""
    try:
        return openpyxl.load_workbook(path, data_only=True)
    except ValueError:
        pass
    buf = io.BytesIO()
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'xl/styles.xml':
                xml = data.decode('utf-8')
                m = re.search(r'<[a-z]*:?borders\b.*?</[a-z]*:?borders>', xml, re.S)
                if m:
                    sec = re.sub(
                        r'(style=")([^"]*)(")',
                        lambda mm: mm.group(0) if mm.group(2) in ALLOWED_BORDER_STYLES
                                   else mm.group(1) + 'thin' + mm.group(3),
                        m.group(0),
                    )
                    xml = xml[:m.start()] + sec + xml[m.end():]
                xml = re.sub(
                    r'rgb="([^"]*)"',
                    lambda mm: mm.group(0) if re.fullmatch(r'[0-9A-Fa-f]{8}', mm.group(1))
                               else 'rgb="FF000000"',
                    xml,
                )
                data = xml.encode('utf-8')
            zout.writestr(item, data)
    buf.seek(0)
    return openpyxl.load_workbook(buf, data_only=True)


def get_group_schedule(ws, group: str) -> dict:
    """Возвращает {день: {пара: (предмет, преподаватель, аудитория)}}."""
    header_row = col_subj = col_aud = None
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if v and f'Группа {group}' in str(v):
                header_row, col_subj = r, c
                for c2 in range(c + 1, ws.max_column + 1):
                    if ws.cell(r, c2).value == 'Ауд.':
                        col_aud = c2
                        break
                break
        if header_row:
            break
    if not header_row:
        raise ValueError(f'Группа {group} не найдена на листе')

    schedule, day = {}, None
    r = header_row + 2
    while r <= ws.max_row:
        v1 = ws.cell(r, 1).value
        if v1 == 'Дни недели':
            break
        if v1:
            day = str(v1).strip().title()
        pair = ws.cell(r, 3).value
        if pair and day:
            subj = ws.cell(r, col_subj).value
            if subj:
                lines = [l.strip() for l in str(subj).split('\n') if l.strip()]
                aud = ws.cell(r, col_aud).value if col_aud else None
                aud = str(aud).replace('\n', '/') if aud else ''
                schedule.setdefault(day, {})[str(pair)] = (
                    lines[0], lines[1] if len(lines) > 1 else '', aud)
        r += 1
    return schedule


def match_day(text: str) -> str | None:
    """Находит день недели по началу слова ('сре', 'ПЯТ', 'вторник')."""
    text = text.strip().lower()
    matches = [d for d in WEEKDAYS_RU if d.lower().startswith(text)]
    return matches[0] if len(matches) == 1 else None


def format_day(schedule: dict, day: str) -> str:
    """Красивое сообщение с парами на день."""
    pairs = schedule.get(day, {})
    lines = [f'📅 *{day}* — группа {GROUP}']
    if not pairs:
        lines.append('занятий нет 🎉')
    for pair, (name, teacher, aud) in pairs.items():
        lines.append(f'\n*{pair}* — {name}')
        if teacher:
            lines.append(f'    👤 {teacher}')
        if aud:
            lines.append(f'    🚪 ауд. {aud}')
    return '\n'.join(lines)

"""
def build_days_keyboard() -> ReplyKeyboardMarkup:
    buttons = [[KeyboardButton(text=d)] for d in WEEKDAYS_RU]
    return ReplyKeyboardMarkup(buttons, resize_keyboard=True)
"""

# ------------------------------ бот ------------------------------
def get_user_keyboard():
    markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
    # Добавляем дни недели
    markup.row(types.KeyboardButton("Понедельник"), types.KeyboardButton("Вторник"), types.KeyboardButton("Среда"))
    markup.row(types.KeyboardButton("Четверг"), types.KeyboardButton("Пятница"))
    # И кнопку связи
    markup.row(types.KeyboardButton("Написать админу"))
    return markup

# Клавиатура для режима написания (с кнопкой отмены)
def get_cancel_keyboard():
    markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
    markup.add(types.KeyboardButton("Отмена"))
    return markup

bot = AsyncTeleBot(BOT_TOKEN)

# Расписание читается один раз при старте и хранится в памяти
wb = load_workbook_safe(LOCAL_PATH)
SCHEDULE = get_group_schedule(wb[wb.sheetnames[0]], GROUP)
print(f'Расписание группы {GROUP} загружено.')


@bot.message_handler(commands=['start'])
async def start(message):
    if message.chat.id == Creator:
        await bot.send_message(
            message.chat.id,
            'Приветствую вас, хозяин!',
            #parse_mode='Markdown',
            reply_markup=get_main_keyboard(),
        )
    else:
        await bot.send_message(
            message.chat.id,
            f'Привет! Я бот расписания группы *{GROUP}*.\n'
            f'Напиши день недели (например, «среда») или нажми кнопку 👇',
            parse_mode='Markdown',
            reply_markup=get_main_keyboard(),
        )


@bot.message_handler(
    func=lambda m: m.text is not None and match_day(m.text) is not None, 
    content_types=['text']
)
async def handle_day(message):
    day = match_day(message.text)
    if not day:
        await bot.send_message(
            message.chat.id,
            'Не понял 🤔 Напиши день недели, например: «среда»',
            reply_markup=get_main_keyboard(),
        )
        return
        """
        try:
            with open("mem.jpeg", "rb") as photo:
                await bot.send_photo(message.chat.id, photo)
        except FileNotFoundError:
            await bot.reply_to(message, "Файл не найден.")
        except Exception as e:
            await bot.send_message(message.chat.id, f"❌ Ошибка при отправке: {e}")
        """

    reply_markup=get_main_keyboard()
    await bot.send_message(
        message.chat.id,
        format_day(SCHEDULE, day),
        parse_mode='Markdown',
        reply_markup=get_main_keyboard(),
    )
    

@bot.message_handler(func=lambda m: m.text.lower() == "написать админу" and m.from_user.id != Creator )
async def start_writing(message):
    # Добавляем ID пользователя в список активных
    ACTIVE_CHATS.add(message.from_user.id)
    await bot.send_message(
        message.chat.id,
        "Пиши сюда. Я передам твое сообщение администратору. (Нажми Отмена», чтобы выйти)",
        reply_markup=get_cancel_keyboard()
    )

@bot.message_handler(func=lambda m: m.text.lower() == "отмена" and m.from_user.id != Creator )
async def cancel_writing(message):
    # Удаляем ID из списка
    ACTIVE_CHATS.discard(message.from_user.id)
    await bot.send_message(
        message.chat.id,
        "Хорошо, больше не пересылаю. Если что, нажми кнопку заново.",
        reply_markup=get_user_keyboard()
    )

@bot.message_handler(
    func=lambda m: m.from_user.id in ACTIVE_CHATS and m.from_user.id != Creator and m.text.lower() != "отмена" and (m.text is None or match_day(m.text) is None),
    content_types=['text', 'photo', 'video', 'document', 'audio', 'voice', 'sticker'])
async def forward_to_admin(message):
    try:
        # Пересылаем сообщение вам (админу)
        await bot.forward_message(chat_id=Creator , from_chat_id=message.chat.id, message_id=message.message_id)
        
        # Отправляем пользователю подтверждение
        await bot.send_message(message.chat.id, "✅ Сообщение доставлено!")
    except Exception as e:
        await bot.send_message(message.chat.id, "❌ Ошибка при отправке. Попробуйте позже.")

if __name__ == '__main__':
    asyncio.run(bot.polling())
