import csv
import logging
import os
import re
from datetime import datetime
from typing import Any, Awaitable, Callable, Dict

from aiogram import BaseMiddleware, Bot, Dispatcher, F, Router
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.exceptions import TelegramBadRequest
from aiogram.filters import Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    CallbackQuery, FSInputFile, InlineKeyboardButton, InlineKeyboardMarkup,
    KeyboardButton, Message, ReplyKeyboardMarkup, TelegramObject
)
from aiohttp import web
from aiogram.webhook.aiohttp_server import SimpleRequestHandler, setup_application

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# --- Настройка логирования ---
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s"
)
logger = logging.getLogger(__name__)

# ==================== НАСТРОЙКИ ====================
BOT_TOKEN = os.getenv("BOT_TOKEN")
ADMIN_CHAT_ID = int(os.getenv("ADMIN_CHAT_ID", "0"))
ADMIN_USER_IDS = {
    int(x) for x in os.getenv("ADMIN_USER_IDS", "").split(",") if x.strip().isdigit()
}
BASE_WEBHOOK_URL = os.getenv("BASE_WEBHOOK_URL", "").rstrip("/")
PORT = int(os.getenv("PORT", 8080))

if not BOT_TOKEN:
    raise RuntimeError("Критическая ошибка: BOT_TOKEN не задан в переменных окружения")
CSV_FILE = "/tmp/leads.csv"
PHONE_REGEX = re.compile(r"^\+?[\d\s\-\(\)]{10,20}$")

# --- Инициализация ---
bot = Bot(token=BOT_TOKEN, default=DefaultBotProperties(parse_mode=ParseMode.HTML))
dp = Dispatcher()
router = Router()
dp.include_router(router)

leads_storage: dict[int, dict] = {}
_lead_counter = 0


class LeadForm(StatesGroup):
    service = State()
    name = State()
    phone = State()


class ThrottlingMiddleware(BaseMiddleware):
    """Антифлуд: ограничивает 1 сообщение в секунду на пользователя."""
    def __init__(self, rate_limit: float = 1.0):
        super().__init__()
        self.rate_limit = rate_limit
        self.user_last: dict[int, float] = {}

    async def __call__(
        self,
        handler: Callable[[TelegramObject, Dict[str, Any]], Awaitable[Any]],
        event: TelegramObject,
        data: Dict[str, Any],
    ) -> Any:
        import time
        user = data.get("event_from_user")
        if user is None:
            return await handler(event, data)

        now = time.monotonic()
        if now - self.user_last.get(user.id, 0.0) < self.rate_limit:
            if isinstance(event, CallbackQuery):
                await event.answer()
            elif isinstance(event, Message):
                await event.answer("Слишком часто. Подождите секунду.")
            return

        self.user_last[user.id] = now
        return await handler(event, data)

dp.message.middleware(ThrottlingMiddleware())
dp.callback_query.middleware(ThrottlingMiddleware())


# --- Клавиатуры ---
def get_main_menu() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="Записаться на услугу")],
            [KeyboardButton(text="Прайс-лист")],
            [KeyboardButton(text="Контакты")],
        ],
        resize_keyboard=True,
    )

def get_cancel_kb() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text="Отменить запись")]],
        resize_keyboard=True,
    )

def get_phone_kb() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="Отправить контакт", request_contact=True)],
            [KeyboardButton(text="Отменить запись")],
        ],
        resize_keyboard=True,
    )

def get_services_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="Мойка", callback_data="service:Мойка")],
            [InlineKeyboardButton(text="Полировка", callback_data="service:Полировка")],
            [InlineKeyboardButton(text="Химчистка", callback_data="service:Химчистка")],
        ]
    )

def get_admin_kb(lead_id: int, lead: dict) -> InlineKeyboardMarkup | None:
    rows = []
    if not lead.get("taken_by"):
        rows.append([InlineKeyboardButton(text="Взять в работу", callback_data=f"take:{lead_id}")])
    
    url = f"tg://user?id={lead['user_id']}" if lead.get("user_id") else (
        f"https://t.me/{lead['username']}" if lead.get("username") else None
    )
    if url:
        rows.append([InlineKeyboardButton(text="Связаться с клиентом", url=url)])
    
    return InlineKeyboardMarkup(inline_keyboard=rows) if rows else None


# --- Утилиты ---
def is_valid_phone(phone: str) -> bool:
    cleaned = phone.strip()
    if not PHONE_REGEX.fullmatch(cleaned):
        return False
    digits = re.sub(r"\D", "", cleaned)
    return 10 <= len(digits) <= 15

def save_lead_to_csv(service: str, name: str, phone: str, username: str | None) -> None:
    file_exists = os.path.isfile(CSV_FILE)
    with open(CSV_FILE, mode="a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f, delimiter=";")
        if not file_exists:
            writer.writerow(["Дата", "Услуга", "Имя", "Телефон", "Username"])
        writer.writerow([
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            service, name, phone,
            f"@{username}" if username else "—",
        ])

def csv_to_xlsx() -> str:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Заявки"
    with open(CSV_FILE, encoding="utf-8") as f:
        for row in csv.reader(f, delimiter=";"):
            ws.append(row)
    # Сохраняем тоже в /tmp
    path = f"/tmp/leads_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    wb.save(path)
    return path


# --- Хендлеры ---
@router.message(CommandStart())
async def cmd_start(message: Message) -> None:
    await message.answer(
        "Добро пожаловать в студию детейлинга.\n\nВыберите действие на клавиатуре ниже.",
        reply_markup=get_main_menu(),
    )

@router.message(F.text == "Прайс-лист")
async def show_price(message: Message) -> None:
    await message.answer(
        "Прайс-лист:\n\nМойка — от 500 руб.\nПолировка — от 3000 руб.\nХимчистка — от 2500 руб.\n\n"
        "Точная стоимость зависит от автомобиля."
    )

@router.message(F.text == "Контакты")
async def show_contacts(message: Message) -> None:
    await message.answer(
        "Наши контакты:\n\nАдрес: г. Москва, ул. Примерная, д. 1\nТелефон: +7 (999) 123-45-67\nВремя работы: ежедневно 9:00–21:00"
    )

@router.message(F.text == "Отменить запись")
async def cancel_lead(message: Message, state: FSMContext) -> None:
    if await state.get_state() is None:
        await message.answer("Нечего отменять.", reply_markup=get_main_menu())
        return
    await state.clear()
    await message.answer("Запись отменена. Возвращаемся в главное меню.", reply_markup=get_main_menu())

@router.message(F.text == "Записаться на услугу")
async def start_lead(message: Message, state: FSMContext) -> None:
    await state.clear()
    await state.set_state(LeadForm.service)
    await message.answer("Шаг 1 из 3. Выберите услугу:", reply_markup=get_services_kb())

@router.callback_query(LeadForm.service, F.data.startswith("service:"))
async def process_service(callback: CallbackQuery, state: FSMContext) -> None:
    service = callback.data.split(":", 1)[1]
    await state.update_data(service=service)
    await state.set_state(LeadForm.name)

    await callback.answer()
    await callback.message.edit_text(f"Вы выбрали: {service}\n\nШаг 2 из 3. Введите ваше имя:")
    await callback.message.answer("Для отмены нажмите кнопку ниже.", reply_markup=get_cancel_kb())

@router.message(LeadForm.name, F.text)
async def process_name(message: Message, state: FSMContext) -> None:
    name = message.text.strip()
    if len(name) < 2:
        await message.answer("Имя слишком короткое. Попробуйте еще раз:")
        return

    await state.update_data(name=name)
    await state.set_state(LeadForm.phone)
    await message.answer(
        f"Приятно познакомиться, {name}.\n\nШаг 3 из 3. Отправьте номер телефона:\n"
        "Нажмите «Отправить контакт» или введите вручную.",
        reply_markup=get_phone_kb(),
    )

@router.message(LeadForm.phone, F.contact)
async def process_phone_contact(message: Message, state: FSMContext) -> None:
    if message.contact.user_id and message.contact.user_id != message.from_user.id:
        await message.answer("Пожалуйста, отправьте свой собственный контакт.")
        return

    phone = message.contact.phone_number
    if not phone.startswith("+"):
        phone = "+" + phone

    if not is_valid_phone(phone):
        await message.answer("Не удалось распознать номер. Введите его вручную.")
        return

    await finish_lead(message, state, phone)

@router.message(LeadForm.phone, F.text)
async def process_phone_text(message: Message, state: FSMContext) -> None:
    phone = message.text.strip()
    if not is_valid_phone(phone):
        await message.answer("Введенный номер не соответствует формату.\nВведите номер в формате +79991234567 или нажмите «Отправить контакт».")
        return

    await finish_lead(message, state, phone)

async def finish_lead(message: Message, state: FSMContext, phone: str) -> None:
    global _lead_counter
    data = await state.get_data()
    service, name = data["service"], data["name"]
    username = message.from_user.username
    user_id = message.from_user.id

    save_lead_to_csv(service, name, phone, username)
    
    _lead_counter += 1
    lead_id = _lead_counter
    lead = {
        "service": service, "name": name, "phone": phone,
        "username": username, "user_id": user_id,
        "taken_by": None, "notify_text": ""
    }
    leads_storage[lead_id] = lead

    text = (
        f"НОВАЯ ЗАЯВКА #{lead_id}\n"
        "------------------------\n"
        f"Услуга: {service}\nИмя: {name}\nТелефон: {phone}\n"
        f"Username: {'@' + username if username else '—'}\n"
        "------------------------\n"
        f"{datetime.now().strftime('%d.%m.%Y %H:%M')}"
    )
    lead["notify_text"] = text
    await bot.send_message(chat_id=ADMIN_CHAT_ID, text=text, reply_markup=get_admin_kb(lead_id, lead))
    logger.info(f"Новая заявка #{lead_id} от {name} ({phone})")

    await message.answer(
        "Спасибо. Ваша заявка принята.\n\n"
        f"Услуга: {service}\nИмя: {name}\nТелефон: {phone}\n\n"
        "Мы свяжемся с вами в ближайшее время.",
        reply_markup=get_main_menu(),
    )
    await state.clear()


@router.callback_query(F.data.startswith("take:"))
async def take_lead(callback: CallbackQuery) -> None:
    if callback.from_user.id not in ADMIN_USER_IDS:
        await callback.answer("Нет прав.", show_alert=True)
        return

    lead_id = int(callback.data.split(":", 1)[1])
    lead = leads_storage.get(lead_id)
    
    if not lead:
        await callback.answer("Заявка не найдена.", show_alert=True)
        return
    if lead.get("taken_by"):
        await callback.answer(f"Уже в работе у {lead['taken_by']}", show_alert=True)
        return

    manager = callback.from_user.full_name
    lead["taken_by"] = manager
    new_text = lead["notify_text"] + f"\n\nСтатус: В работе\nМенеджер: {manager}"
    
    try:
        await callback.message.edit_text(new_text, reply_markup=get_admin_kb(lead_id, lead))
    except TelegramBadRequest:
        pass
    
    await callback.answer("Взято в работу")


@router.message(Command("export"))
async def cmd_export(message: Message) -> None:
    if message.from_user.id not in ADMIN_USER_IDS:
        await message.answer("Команда доступна только администратору.")
        return
    if not os.path.isfile(CSV_FILE):
        await message.answer("Файл с заявками отсутствует.")
        return

    ts = datetime.now().strftime("%Y%m%d_%H%M")
    await message.answer_document(
        FSInputFile(CSV_FILE, filename=f"leads_{ts}.csv"),
        caption=f"Заявки на {datetime.now().strftime('%d.%m.%Y %H:%M')}"
    )

    if HAS_OPENPYXL:
        try:
            xlsx_path = csv_to_xlsx()
            await message.answer_document(FSInputFile(xlsx_path, filename=f"leads_{ts}.xlsx"))
            os.remove(xlsx_path)
        except Exception as e:
            logger.error(f"Ошибка Excel: {e}")
            await message.answer("Ошибка при формировании Excel файла.")


# ==================== ВЕБХУК ДЛЯ WASMER ====================
async def on_startup(bot: Bot) -> None:
    """Устанавливает вебхук при старте приложения."""
    webhook_url = f"{BASE_WEBHOOK_URL}/webhook"
    await bot.set_webhook(webhook_url, drop_pending_updates=True)
    logger.info(f"Вебхук установлен на {webhook_url}")

def main() -> None:
    dp.startup.register(on_startup)

    app = web.Application()
    app.router.add_get("/", lambda request: web.Response(text="Bot is alive!"))

    webhook_requests_handler = SimpleRequestHandler(
        dispatcher=dp,
        bot=bot,
    )
    webhook_requests_handler.register(app, path="/webhook")
    setup_application(app, dp, bot=bot)

    web.run_app(app, host="0.0.0.0", port=PORT)

if __name__ == "__main__":
    main()
