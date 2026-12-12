from __future__ import annotations

import asyncio
import json
import logging
import os
import random
import re
import tempfile
import time
import uuid
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from aiohttp import web
from aiogram import Bot, Dispatcher, F, Router
from aiogram.client.session.aiohttp import AiohttpSession
from aiogram.enums import ChatMemberStatus
from aiogram.exceptions import (
    TelegramBadRequest,
    TelegramNetworkError,
    TelegramRetryAfter,
)
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    CallbackQuery,
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)
from aiogram.utils.keyboard import InlineKeyboardBuilder
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from dotenv import load_dotenv
from google import genai

from database import (
    add_channel,
    add_user,
    check_and_update_limit,
    close_db,
    get_all_users,
    get_channels,
    get_remaining_cooldown,
    get_subscription_mode,
    get_user_count,
    init_db,
    release_limit,
    remove_channel,
    set_subscription_mode,
)
from slides_builder import (
    MAX_SLIDES,
    MIN_SLIDES,
    build_presentation,
    clean_markdown,
    ensure_min_slides,
)

load_dotenv()

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
)
logger = logging.getLogger(__name__)

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
ADMIN_ID = int(os.getenv("ADMIN_ID", "0") or 0)

SERVICE_NAMES = {
    "slayd": "Taqdimot (Slayd)",
    "mustaqil_ish": "Mustaqil ish",
    "referat": "Referat",
    "tezis": "Tezis",
    "maqola": "Maqola",
}

BUTTON_TO_SERVICE = {
    "🆕 Taqdimot (Slayd) Yaratish": "slayd",
    "📁 Mustaqil Ish Yaratish": "mustaqil_ish",
    "📚 Referat Yaratish": "referat",
    "🎓 Tezis yaratish": "tezis",
    "✅ Maqola yaratish": "maqola",
}

router = Router()


def parse_env_channels() -> list[tuple[str, str]]:
    """Legacy .env-based channel list, used only once to migrate into the DB."""
    channels = []
    for item in os.getenv("REQUIRED_CHANNELS", "").split(","):
        if not item.strip():
            continue
        name, _, url = item.partition("|")
        name = name.strip()
        url = url.strip() or f"https://t.me/{name.lstrip('@')}"
        channels.append((name, url))
    return channels


async def migrate_env_channels_if_needed() -> None:
    """One-time migration: if the DB has no channels yet but .env has
    REQUIRED_CHANNELS set, copy them into the DB so nothing is lost."""
    if await get_channels():
        return
    for name, url in parse_env_channels():
        channel_ref = name if name.startswith("@") else f"@{name.lstrip('@')}"
        await add_channel(channel_ref, name, url)


class WorkState(StatesGroup):
    waiting_for_topic = State()
    waiting_for_ad = State()
    waiting_for_channel_add = State()


def main_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="🆕 Taqdimot (Slayd) Yaratish")],
            [
                KeyboardButton(text="📁 Mustaqil Ish Yaratish"),
                KeyboardButton(text="📚 Referat Yaratish"),
            ],
            [
                KeyboardButton(text="🎓 Tezis yaratish"),
                KeyboardButton(text="✅ Maqola yaratish"),
            ],
        ],
        resize_keyboard=True,
        input_field_placeholder="Xizmatni tanlang",
    )


def subscription_keyboard(channels: list[tuple[str, str, str]]) -> InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    for channel_ref, title, url in channels:
        builder.add(InlineKeyboardButton(text=f"Obuna bo‘lish: {title}", url=url))
    builder.add(InlineKeyboardButton(text="Obunani tekshirish", callback_data="check_subscription"))
    builder.adjust(1)
    return builder.as_markup()


async def get_missing_channels(bot: Bot, user_id: int) -> list[tuple[str, str, str]]:
    """Foydalanuvchi hali obuna bo'lmagan majburiy kanallar ro'yxatini
    qaytaradi (masalan, 3 tadan 2 tasiga obuna bo'lgan bo'lsa, faqat
    qolgan 1 tasini qaytaradi — barcha 3 tasini emas)."""
    channels = await get_channels()
    if not channels:
        return []

    # "soft" rejimda haqiqiy tekshiruv qilinmaydi — shuning uchun bot
    # kanallarda admin bo'lishi shart emas.
    if await get_subscription_mode() == "soft":
        return []

    missing: list[tuple[str, str, str]] = []
    for channel_ref, title, url in channels:
        try:
            member = await bot.get_chat_member(channel_ref, user_id)
            if member.status in {ChatMemberStatus.LEFT, ChatMemberStatus.KICKED}:
                missing.append((channel_ref, title, url))
        except (TelegramBadRequest, TelegramNetworkError) as exc:
            logger.warning("Subscription check failed for %s: %s", channel_ref, exc)
            missing.append((channel_ref, title, url))
    return missing


async def is_subscribed(bot: Bot, user_id: int) -> bool:
    return not await get_missing_channels(bot, user_id)


async def require_subscription(message: Message, bot: Bot) -> bool:
    user = message.from_user
    if not user:
        return False
    missing = await get_missing_channels(bot, user.id)
    if not missing:
        return True
    await message.answer(
        "Botdan foydalanish uchun quyidagi kanal(lar)ga obuna bo‘ling:",
        reply_markup=subscription_keyboard(missing),
    )
    return False


def safe_filename(value: str) -> str:
    cleaned = re.sub(r"[^a-zA-Z0-9_-]+", "_", value)
    return cleaned[:48].strip("_") or "material"


_HEADING_RE = re.compile(r"^#{1,6}\s*(.+)$")


def format_remaining(hours: float) -> str:
    """23.92781 kabi qiymatni "23 soat 56 daqiqa" ko'rinishiga o'tkazadi."""
    total_minutes = round(hours * 60)
    h, m = divmod(total_minutes, 60)
    if h and m:
        return f"{h} soat {m} daqiqa"
    if h:
        return f"{h} soat"
    return f"{max(m, 1)} daqiqa"


# ---------------------------------------------------------------------------
# AI orqali kontent generatsiya qilish — strukturaviy JSON so'raladi.
# ---------------------------------------------------------------------------

_JSON_FENCE_RE = re.compile(r"^```(?:json)?\s*|\s*```$", re.MULTILINE)

SLIDES_SCHEMA_HINT = f"""Faqat quyidagi JSON formatida javob bering, boshqa hech qanday matn, izoh yoki markdown qo'shmang:
{{
  "title": "Taqdimotning qisqa va aniq sarlavhasi",
  "slides": [
    {{"title": "Slayd sarlavhasi", "bullets": ["Qisqa va aniq punkt 1", "Qisqa va aniq punkt 2", "Qisqa va aniq punkt 3"]}}
  ]
}}
Talablar:
- KAMIDA {MIN_SLIDES} ta, ko'pi bilan {MAX_SLIDES} ta slayd yarating (kirish, asosiy mavzular bir nechta bo'limga bo'linib, xulosa mantig'ida). {MIN_SLIDES} tadan kam slayd yaratish TAQIQLANADI — mavzuni kerak bo'lsa mayda kichik pastki mavzularga bo'lib, slaydlar sonini oshiring.
- Har bir slaydda 3 tadan 5 tagacha bullet bo'lsin.
- Har bir bullet 1-2 gapdan oshmasin, telegraf uslubida emas, tushunarli va ma'noli yozing.
- Markdown belgilaridan (**, ##, -, `) foydalanmang, bullet matnini toza yozing."""

DOCUMENT_SCHEMA_HINT = """Faqat quyidagi JSON formatida javob bering, boshqa hech qanday matn, izoh yoki markdown qo'shmang:
{
  "title": "Ish sarlavhasi",
  "sections": [
    {"heading": "Kirish", "paragraphs": ["Chuqur va atroflicha yozilgan paragraf matni."]},
    {"heading": "1-bob: ...", "paragraphs": ["..."], "bullets": ["Ixtiyoriy: agar shu bo'limda ro'yxat kerak bo'lsa"]},
    {"heading": "Xulosa", "paragraphs": ["..."]}
  ]
}
Talablar:
- Kamida 5 ta, ko'pi bilan 8 ta bo'lim (Kirish va Xulosa shart).
- Har bir bo'limda kamida 2 ta chuqur, mazmunli paragraf bo'lsin (har biri 3-5 gap).
- "bullets" maydoni faqat ro'yxat mantiqan kerak bo'lgan joyda ishlatilsin, aks holda uni umuman qo'shmang.
- Markdown belgilaridan (**, ##, -, `) foydalanmang."""


def _extract_json(raw_text: str) -> dict:
    text = raw_text.strip()
    text = _JSON_FENCE_RE.sub("", text).strip()
    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end != -1 and end > start:
        text = text[start : end + 1]
    return json.loads(text)


def _call_gemini(prompt: str) -> str:
    client = genai.Client(api_key=GEMINI_API_KEY)

    candidate_models = [
        "gemini-flash-latest",
        "gemini-3.6-flash",
        "gemini-pro-latest",
        "gemini-3.1-pro-preview",
    ]

    last_exception: Exception | None = None
    for model_name in candidate_models:
        for attempt in range(2):
            try:
                logger.info("Model sinab ko'rilmoqda: %s (urinish %d)", model_name, attempt + 1)
                response = client.models.generate_content(
                    model=model_name,
                    contents=prompt,
                )
                if response and response.text:
                    return response.text.strip()
                last_exception = RuntimeError(f"{model_name} bo'sh javob qaytardi.")
                break
            except Exception as e:
                logger.warning("Model %s xatosi (urinish %d): %s", model_name, attempt + 1, e)
                last_exception = e
                is_overloaded = "503" in str(e) or "UNAVAILABLE" in str(e)
                if is_overloaded and attempt == 0:
                    time.sleep(3)
                    continue
                break

    raise last_exception or RuntimeError("Barcha Gemini modellarida xatolik yuz berdi.")


def generate_slides_data(topic: str) -> dict:
    prompt = f"""Siz tajribali o'zbek tilidagi taqdimot muallifisiz.
Mavzu: {topic}

{SLIDES_SCHEMA_HINT}"""
    raw = _call_gemini(prompt)
    try:
        data = _extract_json(raw)
        slides = data.get("slides") or []
        if not slides:
            raise ValueError("slides bo'sh")
        data["slides"] = ensure_min_slides(slides)
        return data
    except (json.JSONDecodeError, ValueError, AttributeError) as exc:
        logger.warning("Slayd JSON parse xatosi, fallback ishlatiladi: %s", exc)
        return _fallback_slides_from_text(topic, raw)


def generate_document_data(service: str, topic: str) -> dict:
    prompt = f"""Siz tajribali o'zbek tilidagi akademik muallifsiz.
{SERVICE_NAMES.get(service, 'Material')} uchun chuqur va atroflicha matn yarating.
Mavzu: {topic}

{DOCUMENT_SCHEMA_HINT}"""
    raw = _call_gemini(prompt)
    try:
        data = _extract_json(raw)
        sections = data.get("sections") or []
        if not sections:
            raise ValueError("sections bo'sh")
        return data
    except (json.JSONDecodeError, ValueError, AttributeError) as exc:
        logger.warning("Hujjat JSON parse xatosi, fallback ishlatiladi: %s", exc)
        return _fallback_document_from_text(topic, raw)


def _fallback_slides_from_text(topic: str, raw_text: str) -> dict:
    lines = []
    for raw_line in raw_text.split("\n"):
        raw_line = raw_line.strip()
        if not raw_line:
            continue
        text, _ = clean_markdown(raw_line)
        if text:
            lines.append(text)

    chunks = [lines[i : i + 3] for i in range(0, len(lines), 3)]
    slides = [
        {"title": f"{idx + 1}-qism", "bullets": chunk}
        for idx, chunk in enumerate(chunks[:MAX_SLIDES])
    ]
    return {"title": topic, "slides": slides or [{"title": topic, "bullets": [topic]}]}


def _fallback_document_from_text(topic: str, raw_text: str) -> dict:
    sections: list[dict] = []
    current_heading = "Kirish"
    current_paragraphs: list[str] = []

    def _flush() -> None:
        if current_paragraphs:
            sections.append({"heading": current_heading, "paragraphs": list(current_paragraphs)})

    for raw_line in raw_text.split("\n"):
        raw_line = raw_line.strip()
        if not raw_line:
            continue
        heading_match = _HEADING_RE.match(raw_line)
        if heading_match:
            _flush()
            current_heading = heading_match.group(1).strip()
            current_paragraphs = []
            continue

        text, _ = clean_markdown(raw_line)
        if text:
            current_paragraphs.append(text)
    _flush()

    return {"title": topic, "sections": sections or [{"heading": topic, "paragraphs": [raw_text.strip() or topic]}]}


# ---------------------------------------------------------------------------
# Word hujjat yaratish — strukturaviy JSON asosida, to'g'ri Heading
# darajalari, "List Bullet" uslubi va sarlavhalar ostida aksent chiziq bilan.
# ---------------------------------------------------------------------------

DOC_THEMES = ["1D4ED8", "0F766E", "9A3412", "7C3AED", "B91C6C", "0369A1"]


def _set_paragraph_bottom_border(paragraph, color_hex: str, size: int = 10) -> None:
    """Paragraf ostiga rangli chiziq (bo'luvchi) qo'shadi — sarlavhalarni
    yanada dizaynliroq ko'rsatish uchun."""
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), color_hex)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def build_document(service: str, topic: str, data: dict) -> Path:
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.9)
    section.bottom_margin = Inches(0.9)
    section.left_margin = Inches(1.0)
    section.right_margin = Inches(0.8)

    accent_hex = random.choice(DOC_THEMES)
    accent = RGBColor.from_string(accent_hex)
    title_text = data.get("title") or topic

    # --- Muqova sahifasi ---
    document.add_paragraph("\n\n")
    kicker = document.add_paragraph(SERVICE_NAMES.get(service, "Hujjat").upper())
    kicker.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if kicker.runs:
        kicker.runs[0].font.size = Pt(12)
        kicker.runs[0].font.color.rgb = accent
        kicker.runs[0].bold = True

    title = document.add_heading(title_text, level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in title.runs:
        run.font.color.rgb = accent
    _set_paragraph_bottom_border(title, accent_hex, size=16)

    subtitle = document.add_paragraph(f"Mavzu: {topic}")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if subtitle.runs:
        subtitle.runs[0].italic = True
        subtitle.runs[0].font.size = Pt(13)

    document.add_page_break()

    # --- Asosiy qism ---
    for sec in data.get("sections", []):
        heading_text = (sec.get("heading") or "").strip()
        if heading_text:
            h = document.add_heading(heading_text, level=1)
            for r in h.runs:
                r.font.color.rgb = accent
            _set_paragraph_bottom_border(h, accent_hex, size=8)

        for para_text in sec.get("paragraphs", []) or []:
            para_text = (para_text or "").strip()
            if not para_text:
                continue
            p = document.add_paragraph(para_text)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            if p.runs:
                p.runs[0].font.size = Pt(12)

        for bullet_text in sec.get("bullets", []) or []:
            bullet_text = (bullet_text or "").strip()
            if not bullet_text:
                continue
            document.add_paragraph(bullet_text, style="List Bullet")

    path = Path(tempfile.gettempdir()) / f"{safe_filename(topic)}_{service}_{uuid.uuid4().hex[:8]}.docx"
    document.save(path)
    return path


async def admin_panel_keyboard() -> InlineKeyboardMarkup:
    mode = await get_subscription_mode()
    mode_label = "🔒 Qattiq (admin talab qiladi)" if mode == "strict" else "🔓 Yumshoq (admin talab qilmaydi)"
    builder = InlineKeyboardBuilder()
    builder.add(InlineKeyboardButton(text="📢 Reklama yuborish", callback_data="adm:ads"))
    builder.add(InlineKeyboardButton(text="➕ Kanal qo'shish", callback_data="adm:addch"))
    builder.add(InlineKeyboardButton(text="➖ Kanal o'chirish", callback_data="adm:rmch"))
    builder.add(InlineKeyboardButton(text="📋 Kanallar ro'yxati", callback_data="adm:listch"))
    builder.add(InlineKeyboardButton(text=f"Obuna rejimi: {mode_label}", callback_data="adm:togglemode"))
    builder.adjust(1)
    return builder.as_markup()


@router.message(Command("admin"))
async def admin_handler(message: Message) -> None:
    if not message.from_user or message.from_user.id != ADMIN_ID:
        return

    await message.answer(
        f"📊 Admin panel.\nFoydalanuvchilar: {await get_user_count()}\n\nKerakli bo'limni tanlang:",
        reply_markup=await admin_panel_keyboard(),
    )


@router.callback_query(F.data.startswith("adm:"))
async def admin_menu_callback(callback: CallbackQuery, state: FSMContext) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID:
        await callback.answer("Bu sizga tegishli emas.", show_alert=True)
        return

    action = callback.data.split(":", 1)[1]

    if action == "ads":
        await callback.answer()
        await state.set_state(WorkState.waiting_for_ad)
        if callback.message:
            await callback.message.answer("Reklama matni, rasm yoki video yuboring.")

    elif action == "addch":
        await callback.answer()
        await state.set_state(WorkState.waiting_for_channel_add)
        mode = await get_subscription_mode()
        if callback.message:
            if mode == "strict":
                await callback.message.answer(
                    "Kanalni qo'shish uchun:\n"
                    "• kanaldan istalgan postni shu yerga forward qiling (eng qulay usul), yoki\n"
                    "• kanal username'ini yuboring, masalan: @mening_kanalim\n\n"
                    "Diqqat: hozir rejim \"Qattiq\" — obuna chinakam tekshiriladi, shuning uchun "
                    "botni oldin o'sha kanalga admin qilib qo'shing.\n\n"
                    "Agar botni admin qilishni istamasangiz, avval rejimni \"Yumshoq\"ga o'zgartiring "
                    "(admin paneldagi \"Obuna rejimi\" tugmasi)."
                )
            else:
                await callback.message.answer(
                    "Kanalni qo'shish uchun:\n"
                    "• kanaldan istalgan postni shu yerga forward qiling, yoki\n"
                    "• kanal username'ini yuboring, masalan: @mening_kanalim\n\n"
                    "Hozir rejim \"Yumshoq\" — obuna chinakam tekshirilmaydi, shuning uchun "
                    "botni bu kanalda admin qilish shart emas."
                )

    elif action == "rmch":
        await callback.answer()
        channels = await get_channels()
        if not channels:
            if callback.message:
                await callback.message.answer("Hozircha hech qanday majburiy kanal yo'q.")
            return
        builder = InlineKeyboardBuilder()
        for channel_ref, title, _url in channels:
            builder.add(InlineKeyboardButton(text=f"🗑 {title}", callback_data=f"rmch:{channel_ref}"))
        builder.adjust(1)
        if callback.message:
            await callback.message.answer("O'chirish uchun kanalni tanlang:", reply_markup=builder.as_markup())

    elif action == "listch":
        await callback.answer()
        channels = await get_channels()
        if not channels:
            text = "Hozircha hech qanday majburiy kanal yo'q."
        else:
            lines = [f"• {title} ({channel_ref})" for channel_ref, title, _url in channels]
            text = "📋 Majburiy kanallar:\n" + "\n".join(lines)
        if callback.message:
            await callback.message.answer(text)

    elif action == "togglemode":
        current = await get_subscription_mode()
        new_mode = "soft" if current == "strict" else "strict"
        await set_subscription_mode(new_mode)
        if new_mode == "soft":
            await callback.answer("Yumshoq rejim yoqildi — admin talab qilinmaydi", show_alert=True)
        else:
            await callback.answer("Qattiq rejim yoqildi — obuna chinakam tekshiriladi", show_alert=True)
        if callback.message:
            await callback.message.edit_reply_markup(reply_markup=await admin_panel_keyboard())


@router.callback_query(F.data.startswith("rmch:"))
async def remove_channel_callback(callback: CallbackQuery) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID:
        await callback.answer("Bu sizga tegishli emas.", show_alert=True)
        return

    channel_ref = callback.data.split(":", 1)[1]
    removed = await remove_channel(channel_ref)
    await callback.answer("✅ O'chirildi" if removed else "Topilmadi", show_alert=True)
    if callback.message:
        await callback.message.edit_reply_markup(reply_markup=None)


@router.message(WorkState.waiting_for_channel_add)
async def channel_add_handler(message: Message, state: FSMContext, bot: Bot) -> None:
    if not message.from_user or message.from_user.id != ADMIN_ID:
        await state.clear()
        return

    await state.clear()

    channel_ref: str | None = None
    title: str | None = None
    url: str | None = None

    forward_chat = message.forward_from_chat
    if forward_chat and forward_chat.type == "channel":
        title = forward_chat.title or "Kanal"
        if forward_chat.username:
            channel_ref = f"@{forward_chat.username}"
            url = f"https://t.me/{forward_chat.username}"
        else:
            channel_ref = str(forward_chat.id)
            try:
                invite = await bot.create_chat_invite_link(forward_chat.id)
                url = invite.invite_link
            except Exception:
                await message.answer(
                    "Bu kanalda username yo'q va men taklif havolasi yarata olmadim. "
                    "Botni kanalda \"Foydalanuvchilarni taklif qilish\" huquqi bilan admin qiling va qaytadan urinib ko'ring."
                )
                return
    elif message.text and message.text.strip():
        username = message.text.strip().lstrip("@")
        if not username:
            await message.answer("Noto'g'ri format. @username yuboring yoki kanal postini forward qiling.")
            return
        channel_ref = f"@{username}"
        url = f"https://t.me/{username}"
        title = f"@{username}"
    else:
        await message.answer("Kanal postini forward qiling yoki @username yuboring.")
        return

    mode = await get_subscription_mode()

    if mode == "strict":
        try:
            me = await bot.get_me()
            bot_member = await bot.get_chat_member(channel_ref, me.id)
            if bot_member.status not in {ChatMemberStatus.ADMINISTRATOR, ChatMemberStatus.CREATOR}:
                await message.answer(
                    f"⚠️ Men {title} kanalida topildim, lekin admin emasman. "
                    "Iltimos, meni o'sha kanalda admin qiling va qaytadan urinib ko'ring.\n\n"
                    "Yoki admin talab qilinmasligi uchun \"Obuna rejimi\"ni \"Yumshoq\"ga o'zgartiring."
                )
                return
        except Exception as e:
            logger.warning("Channel admin check failed for %s: %s", channel_ref, e)
            await message.answer(
                f"⚠️ {title} kanalini topa olmadim. Kanal username'i to'g'riligini va "
                "meni o'sha kanalga admin qilib qo'shganingizni tekshiring, keyin qaytadan urinib ko'ring.\n\n"
                "Yoki admin talab qilinmasligi uchun \"Obuna rejimi\"ni \"Yumshoq\"ga o'zgartiring."
            )
            return

    await add_channel(channel_ref, title, url)
    if mode == "strict":
        await message.answer(
            f"✅ Kanal qo'shildi: {title}\n"
            "Endi yangi foydalanuvchilar botdan foydalanishdan oldin shu kanalga obuna bo'lishlari talab qilinadi."
        )
    else:
        await message.answer(
            f"✅ Kanal qo'shildi: {title}\n"
            "Yumshoq rejimda bo'lgani uchun foydalanuvchilarga faqat obuna bo'lish tugmasi ko'rsatiladi, "
            "lekin bosish majburlanmaydi."
        )


@router.message(Command("start"))
async def start_handler(message: Message, state: FSMContext, bot: Bot) -> None:
    if not message.from_user:
        return
    await state.clear()
    await add_user(message.from_user.id)
    if not await require_subscription(message, bot):
        return
    await message.answer("Assalomu alaykum. Kerakli xizmatni tanlang:", reply_markup=main_keyboard())


@router.callback_query(F.data == "check_subscription")
async def subscription_callback(callback: CallbackQuery, bot: Bot) -> None:
    missing = await get_missing_channels(bot, callback.from_user.id)
    if not missing:
        await callback.answer("Obuna tasdiqlandi!")
        if callback.message:
            await callback.message.edit_text("Obuna tasdiqlandi. Endi botdan foydalanishingiz mumkin.")
            await callback.message.answer("Xizmatni tanlang:", reply_markup=main_keyboard())
    else:
        await callback.answer("Hali barcha kanallarga obuna bo‘lmagansiz.", show_alert=True)
        # Endi faqat obuna bo'lib ulgurmagan kanal(lar)ni ko'rsatamiz —
        # allaqachon obuna bo'lgan kanallar tugmalarini olib tashlaymiz.
        if callback.message:
            try:
                await callback.message.edit_reply_markup(reply_markup=subscription_keyboard(missing))
            except TelegramBadRequest:
                # Xabar matni/tugmalari o'zgarmagan bo'lsa Telegram xato qaytaradi — e'tiborsiz qoldiramiz.
                pass


@router.message(F.text.in_(BUTTON_TO_SERVICE.keys()))
async def service_handler(message: Message, state: FSMContext, bot: Bot) -> None:
    if not message.from_user or not message.text:
        return
    if not await require_subscription(message, bot):
        return

    service = BUTTON_TO_SERVICE[message.text]
    user_id = message.from_user.id

    # Limitni MAVZU SO'RALISHIDAN OLDIN tekshiramiz — foydalanuvchi 24
    # soat ichida shu xizmatdan qayta foydalanolmasa, mavzuni yozishga
    # umuman vaqt sarflamasin va darhol qancha kutish kerakligini bilsin.
    if user_id != ADMIN_ID:
        remaining = await get_remaining_cooldown(user_id, service)
        if remaining is not None:
            await state.clear()
            await message.answer(
                f"Bu xizmatdan qayta foydalanish uchun {format_remaining(remaining)}dan keyin urinib ko'ring."
            )
            return

    await state.set_state(WorkState.waiting_for_topic)
    await state.update_data(service=service)

    await message.answer(f"{SERVICE_NAMES[service]} uchun mavzuni yuboring:")


@router.message(WorkState.waiting_for_topic, F.text)
async def topic_handler(message: Message, state: FSMContext) -> None:
    if not message.text or not message.from_user:
        return

    data = await state.get_data()
    service = data.get("service", "slayd")
    topic = message.text.strip()
    user_id = message.from_user.id

    if len(topic) < 3:
        await message.answer("Mavzu kamida 3 ta belgidan iborat bo‘lsin.")
        return

    if user_id == ADMIN_ID:
        allowed, remaining = True, 0.0
    else:
        allowed, remaining = await check_and_update_limit(user_id, service)
    if not allowed:
        await message.answer(f"Bu xizmatdan qayta foydalanish uchun {format_remaining(remaining)}dan keyin urinib ko'ring.")
        await state.clear()
        return

    await state.clear()
    status_msg = await message.answer("⏳ Material tayyorlanmoqda. Iltimos, kuting...")

    path: Path | None = None
    try:
        design_note = ""
        if service == "slayd":
            slides_data = await asyncio.to_thread(generate_slides_data, topic)
            path, design_summary = await asyncio.to_thread(build_presentation, topic, slides_data)
            download_name = f"{safe_filename(topic)}_slayd.pptx"
            design_note = f"\n🎨 Dizayn: {design_summary}"
        else:
            doc_data = await asyncio.to_thread(generate_document_data, service, topic)
            path = await asyncio.to_thread(build_document, service, topic, doc_data)
            download_name = f"{safe_filename(topic)}_{service}.docx"

        try:
            await status_msg.delete()
        except Exception:
            pass

        await message.answer_document(
            FSInputFile(path, filename=download_name),
            caption=f"✨ {SERVICE_NAMES.get(service)} tayyor bo'ldi!{design_note}",
        )

    except Exception as e:
        logger.exception("Generation failed: %s", e)
        if user_id != ADMIN_ID:
            await release_limit(user_id, service)
        try:
            await status_msg.delete()
        except Exception:
            pass
        await message.answer(
            "Kechirasiz, materialni yaratishda xatolik yuz berdi. "
            "Urinishingiz hisoblanmadi — qaytadan urinib ko'rishingiz mumkin."
        )
    finally:
        if path is not None:
            path.unlink(missing_ok=True)


@router.message(WorkState.waiting_for_topic)
async def topic_invalid_handler(message: Message) -> None:
    await message.answer("Iltimos, mavzuni oddiy matn ko'rinishida yuboring.")


@router.message(WorkState.waiting_for_ad)
async def ad_handler(message: Message, state: FSMContext, bot: Bot) -> None:
    if not message.from_user or message.from_user.id != ADMIN_ID:
        await state.clear()
        return

    await state.clear()
    users = await get_all_users()
    sent = 0
    failed = 0
    await message.answer("🚀 Reklama tarqatilmoqda...")

    for uid in users:
        try:
            await message.copy_to(chat_id=uid)
            sent += 1
        except TelegramRetryAfter as exc:
            await asyncio.sleep(exc.retry_after)
            try:
                await message.copy_to(chat_id=uid)
                sent += 1
            except Exception:
                failed += 1
        except Exception:
            failed += 1
        await asyncio.sleep(0.05)

    await message.answer(
        f"✅ Reklama {sent} ta foydalanuvchiga muvaffaqiyatli yuborildi."
        + (f"\n⚠️ {failed} ta foydalanuvchiga yetkazilmadi (bot bloklangan bo'lishi mumkin)." if failed else "")
    )


async def _start_health_server() -> web.AppRunner | None:
    """Render Web Service (free plan) PORT talab qiladi — agar PORT berilgan
    bo'lsa, oddiy HTTP health-check serverini ishga tushiramiz."""
    port_raw = os.getenv("PORT", "").strip()
    if not port_raw:
        return None

    async def _health(_request: web.Request) -> web.Response:
        return web.Response(text="OK")

    app = web.Application()
    app.router.add_get("/", _health)
    app.router.add_get("/health", _health)
    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", int(port_raw))
    await site.start()
    logger.info("Health-check server listening on 0.0.0.0:%s", port_raw)
    return runner


async def main() -> None:
    if not BOT_TOKEN or not GEMINI_API_KEY or not ADMIN_ID:
        raise RuntimeError("BOT_TOKEN, GEMINI_API_KEY va ADMIN_ID .env faylida sozlanishi kerak")

    await init_db()
    await migrate_env_channels_if_needed()

    # Slayd yaratish (Gemini so'rovi + pptx qurish) va hujjat yaratish
    # (Gemini so'rovi + docx qurish) ikkalasi ham asyncio.to_thread orqali
    # umumiy thread pool'da ishlaydi.
    executor = ThreadPoolExecutor(max_workers=16)
    asyncio.get_running_loop().set_default_executor(executor)

    health_runner = await _start_health_server()
    session = AiohttpSession(timeout=60)
    bot = Bot(BOT_TOKEN, session=session)

    dispatcher = Dispatcher(storage=MemoryStorage())
    dispatcher.include_router(router)

    try:
        await dispatcher.start_polling(bot, allowed_updates=dispatcher.resolve_used_update_types())
    finally:
        if health_runner is not None:
            await health_runner.cleanup()
        await bot.session.close()
        await close_db()
        executor.shutdown(wait=False)


if __name__ == "__main__":
    asyncio.run(main())