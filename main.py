# main.py
# ✅ ONE-FILE “Enterprise” Academic Bot (DeepSeek-only) — user does NOT see "AI writing" messages.
# Features:
# - DeepSeek 100% (OpenAI-compatible SDK, base_url=https://api.deepseek.com)
# - async SQLAlchemy + SQLite
#   - users.id UNIQUE muammosi yo‘q (UPSERT)
#   - rollback (IntegrityError/OperationalError)
#   - soft-migration (missing columns -> auto add)
# - Queue worker (AI navbati) -> ketma-ket ishlaydi, bot yiqilmaydi
# - Wizard (FSM): doc type -> lang -> title -> req -> length -> cite -> format -> generate
# - DOCX/PDF/TEXT export
# - Admin panel: stats, export CSV, setplan, setlimit
# - Tarif/limit: FREE_DAILY_LIMIT, PLANS env, manual payment (screenshot) + admin approve/deny
# - Majburiy kanal obuna: REQUIRED_CHANNELS env
#
# Install:
#   pip install -U aiogram sqlalchemy aiosqlite python-dotenv openai python-docx reportlab
# Run:
#   python main.py
#
# .env minimal:
#   BOT_TOKEN=...
#   AI_PROVIDER=deepseek
#   DEEPSEEK_API_KEY=...
#   DEEPSEEK_BASE_URL=https://api.deepseek.com
#   DEEPSEEK_MODEL=deepseek-chat
#   DATABASE_URL=sqlite+aiosqlite:///./academic_bot.db
#   ADMIN_IDS=123,456
#   FREE_DAILY_LIMIT=5
#   DATA_DIR=./data
# Optional:
#   REQUIRED_CHANNELS=@channel1,@channel2
#   PLANS=pro:20:30000,ultra:999:100000
#   CURRENCY=UZS
#   QUEUE_CONCURRENCY=1

import asyncio
import csv
import hashlib
import logging
import os
import re
import sys
import docx
import re
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Optional, Tuple, List

from dotenv import load_dotenv

from aiogram import Bot, Dispatcher, Router, F
from aiogram.filters import CommandStart, Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import StatesGroup, State
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    Message, CallbackQuery, FSInputFile,
    InlineKeyboardButton
)
from aiogram.utils.keyboard import InlineKeyboardBuilder

from sqlalchemy import (
    String, Integer, DateTime, Text, JSON,
    select, text as sql_text
)
from sqlalchemy.exc import IntegrityError, OperationalError
from sqlalchemy.ext.asyncio import create_async_engine, async_sessionmaker, AsyncSession
from sqlalchemy.orm import DeclarativeBase, Mapped, mapped_column

from docx import Document
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4

from openai import OpenAI
from openai import APIError, RateLimitError


# ================= LOGGING =================
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s"
)
logger = logging.getLogger("academic_bot")


# ================= SETTINGS =================
load_dotenv()

@dataclass
class Settings:
    bot_token: str

    ai_provider: str  # must be deepseek
    deepseek_api_key: str
    deepseek_base_url: str
    deepseek_model: str

    database_url: str
    admin_ids: set[int]

    free_daily_limit: int
    data_dir: str

    queue_concurrency: int

    required_channels: List[str]  # list of @username or chat_id string
    plans_raw: str               # e.g. "pro:20:30000,ultra:999:100000"
    currency: str                # "UZS" display only


def _parse_admin_ids(s: str) -> set[int]:
    out: set[int] = set()
    for part in (s or "").split(","):
        part = part.strip()
        if part.isdigit():
            out.add(int(part))
    return out

def _parse_required_channels(s: str) -> List[str]:
    out = []
    for part in (s or "").split(","):
        part = part.strip()
        if part:
            out.append(part)
    return out

SETTINGS = Settings(
    bot_token=os.getenv("BOT_TOKEN", "").strip(),

    ai_provider=os.getenv("AI_PROVIDER", "deepseek").strip().lower(),
    deepseek_api_key=os.getenv("DEEPSEEK_API_KEY", "").strip(),
    deepseek_base_url=os.getenv("DEEPSEEK_BASE_URL", "https://api.deepseek.com").strip().rstrip("/"),
    deepseek_model=os.getenv("DEEPSEEK_MODEL", "deepseek-chat").strip(),

    database_url=os.getenv("DATABASE_URL", "sqlite+aiosqlite:///./academic_bot.db").strip(),
    admin_ids=_parse_admin_ids(os.getenv("ADMIN_IDS", "")),

    free_daily_limit=int(os.getenv("FREE_DAILY_LIMIT", "5")),
    data_dir=os.getenv("DATA_DIR", "./data").strip(),

    queue_concurrency=int(os.getenv("QUEUE_CONCURRENCY", "1")),

    required_channels=_parse_required_channels(os.getenv("REQUIRED_CHANNELS", "")),
    plans_raw=os.getenv("PLANS", "pro:20:30000,ultra:999:100000"),
    currency=os.getenv("CURRENCY", "UZS"),
)

if not SETTINGS.bot_token:
    print("ERROR: BOT_TOKEN is empty. Please set BOT_TOKEN in .env")
    sys.exit(1)

if SETTINGS.ai_provider != "deepseek":
    print("ERROR: This build is DeepSeek-only. Set AI_PROVIDER=deepseek")
    sys.exit(1)

if not SETTINGS.deepseek_api_key:
    print("ERROR: DEEPSEEK_API_KEY is empty. Please set it in .env")
    sys.exit(1)

Path(SETTINGS.data_dir).mkdir(parents=True, exist_ok=True)


# ================= TIME UTILS =================
def now_utc() -> datetime:
    return datetime.now(timezone.utc)

def today_utc_date() -> datetime:
    n = now_utc()
    return datetime(n.year, n.month, n.day, tzinfo=timezone.utc)

def short_id(prefix: str = "p") -> str:
    raw = f"{prefix}:{datetime.now().isoformat()}:{os.urandom(8).hex()}"
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:12]


# ================= DB MODELS =================
class Base(DeclarativeBase):
    pass


class User(Base):
    __tablename__ = "users"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    username: Mapped[str] = mapped_column(String(128), default="")
    full_name: Mapped[str] = mapped_column(String(256), default="")

    role: Mapped[str] = mapped_column(String(32), default="user")  # user/admin
    plan: Mapped[str] = mapped_column(String(32), default="free")  # free/pro/ultra
    daily_limit: Mapped[int] = mapped_column(Integer, default=5)
    daily_used: Mapped[int] = mapped_column(Integer, default=0)
    last_reset: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=today_utc_date)

    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now_utc)
    last_active: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now_utc)


class Request(Base):
    __tablename__ = "requests"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    user_id: Mapped[int] = mapped_column(Integer, index=True)

    doc_type: Mapped[str] = mapped_column(String(32), default="article")
    language: Mapped[str] = mapped_column(String(16), default="uz")
    title_topic: Mapped[str] = mapped_column(String(512), default="")
    requirements_text: Mapped[str] = mapped_column(Text, default="")
    citation_style: Mapped[str] = mapped_column(String(32), default="GOST")
    length: Mapped[str] = mapped_column(String(32), default="standard")
    export_format: Mapped[str] = mapped_column(String(16), default="DOCX")

    status: Mapped[str] = mapped_column(String(32), default="queued")      # queued/processing/done/error
    result_path: Mapped[Optional[str]] = mapped_column(String(1024), nullable=True)
    result_text: Mapped[Optional[str]] = mapped_column(Text, nullable=True)
    error_text: Mapped[Optional[str]] = mapped_column(Text, nullable=True)

    meta_json: Mapped[Dict[str, Any]] = mapped_column(JSON, default=dict)
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now_utc)


class Payment(Base):
    __tablename__ = "payments"
    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    user_id: Mapped[int] = mapped_column(Integer, index=True)
    invoice_id: Mapped[str] = mapped_column(String(32), index=True, default="")
    plan: Mapped[str] = mapped_column(String(32), default="pro")
    amount: Mapped[int] = mapped_column(Integer, default=0)
    currency: Mapped[str] = mapped_column(String(8), default="UZS")
    status: Mapped[str] = mapped_column(String(16), default="pending")  # pending/approved/denied
    note: Mapped[str] = mapped_column(Text, default="")
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now_utc)


# ================= DB ENGINE =================
engine = create_async_engine(SETTINGS.database_url, echo=False, future=True)
SessionMaker = async_sessionmaker(engine, expire_on_commit=False, class_=AsyncSession)


async def init_db():
    async with engine.begin() as conn:
        await conn.run_sync(Base.metadata.create_all)
    await migrate_sqlite_schema()


async def migrate_sqlite_schema():
    """
    Soft-migration: if old DB exists with missing columns, add them.
    """
    if not SETTINGS.database_url.startswith("sqlite+aiosqlite://"):
        return

    async with SessionMaker() as session:
        async def _cols(table: str) -> set[str]:
            res = await session.execute(sql_text(f"PRAGMA table_info({table})"))
            return {row[1] for row in res.fetchall()}

        # requests
        try:
            req_cols = await _cols("requests")
        except Exception:
            req_cols = set()

        needed_requests = {
            "doc_type": "VARCHAR(32) DEFAULT 'article'",
            "language": "VARCHAR(16) DEFAULT 'uz'",
            "title_topic": "VARCHAR(512) DEFAULT ''",
            "requirements_text": "TEXT DEFAULT ''",
            "citation_style": "VARCHAR(32) DEFAULT 'GOST'",
            "length": "VARCHAR(32) DEFAULT 'standard'",
            "export_format": "VARCHAR(16) DEFAULT 'DOCX'",
            "status": "VARCHAR(32) DEFAULT 'queued'",
            "result_path": "VARCHAR(1024)",
            "result_text": "TEXT",
            "error_text": "TEXT",
            "meta_json": "JSON DEFAULT '{}'",
            "created_at": "DATETIME",
        }

        for col, ddl in needed_requests.items():
            if req_cols and col not in req_cols:
                logger.warning("DB migration: adding requests.%s", col)
                try:
                    await session.execute(sql_text(f"ALTER TABLE requests ADD COLUMN {col} {ddl}"))
                    await session.commit()
                except Exception as e:
                    await session.rollback()
                    logger.error("Migration failed for requests.%s: %s", col, e)

        # users
        try:
            user_cols = await _cols("users")
        except Exception:
            user_cols = set()

        needed_users = {
            "role": "VARCHAR(32) DEFAULT 'user'",
            "plan": "VARCHAR(32) DEFAULT 'free'",
            "daily_limit": f"INTEGER DEFAULT {SETTINGS.free_daily_limit}",
            "daily_used": "INTEGER DEFAULT 0",
            "last_reset": "DATETIME",
            "created_at": "DATETIME",
            "last_active": "DATETIME",
            "username": "VARCHAR(128) DEFAULT ''",
            "full_name": "VARCHAR(256) DEFAULT ''",
        }
        for col, ddl in needed_users.items():
            if user_cols and col not in user_cols:
                logger.warning("DB migration: adding users.%s", col)
                try:
                    await session.execute(sql_text(f"ALTER TABLE users ADD COLUMN {col} {ddl}"))
                    await session.commit()
                except Exception as e:
                    await session.rollback()
                    logger.error("Migration failed for users.%s: %s", col, e)


# ================= DeepSeek LLM CLIENT =================
LLM_CLIENT = OpenAI(api_key=SETTINGS.deepseek_api_key, base_url=SETTINGS.deepseek_base_url)
LLM_MODEL = SETTINGS.deepseek_model

SYSTEM_PROMPT = (  
    "You are an academic writing assistant.\n"  
    "- Write structured, professional, plagiarism-free content.\n"  
    "- Follow user's language and citation style.\n"  
    "- DO NOT invent exact bibliographic facts (DOI/pages/issue) if unknown.\n"  
    "- If real sources are unknown, add 'References (illustrative)' and keep it generic.\n"  
    "- CRITICAL: Write EXACTLY the specified word count for each section.\n"  
    "- NO repetition, NO copy-paste content.\n"  
    "- Each paragraph must be unique and add value.\n"  
    "- Follow the document structure precisely.\n"  
    "- Output must be ready to paste into a document.\n"  
)


async def llm_generate(prompt: str, expected_words: int = None, previous_messages: List[Dict] = None) -> str:
    if previous_messages is None:
        previous_messages = []

    # Har safar to‘liq messages ro‘yxatini yaratamiz
    messages = [
        {"role": "system", "content": SYSTEM_PROMPT},
    ] + previous_messages + [
        {"role": "user", "content": prompt}
    ]

    def _call_sync():
        return LLM_CLIENT.chat.completions.create(
            model=LLM_MODEL,
            messages=messages,
            temperature=0.5,
            max_tokens=int(min(expected_words * 2.5 if expected_words else 8000, 8000)),
        )

    max_retries = 3
    for attempt in range(max_retries):
        try:
            resp = await asyncio.to_thread(_call_sync)
            txt = (resp.choices[0].message.content or "").strip()

            if not txt:
                if attempt < max_retries - 1:
                    await asyncio.sleep(3)
                    continue
                return "❗ Bo‘sh javob qaytdi."

            # Yangi javobni previous_messages ga qo‘shamiz
            previous_messages.append({"role": "user", "content": prompt})
            previous_messages.append({"role": "assistant", "content": txt})

            if expected_words:
                word_count = len(txt.split())
                if word_count < expected_words * 0.7:
                    # Davom ettirish kerak bo‘lsa – yangi prompt yuboramiz
                    cont_prompt = f"Oldingi matnni takrorlamasdan davom ettiring. Yana {expected_words - word_count} so‘z qo‘shing. Yangi fikrlar, chuqur tahlil keltiring."
                    cont_txt = await llm_generate(cont_prompt, expected_words - word_count, previous_messages)
                    if cont_txt.startswith("❗"):
                        return txt  # xato bo‘lsa, faqat birinchi qismini qaytaramiz
                    return txt + "\n\n" + cont_txt

            return txt

        except RateLimitError:
            await asyncio.sleep(10 + attempt * 5)
        except Exception as e:
            logger.error(f"LLM error: {e}")
            if attempt == max_retries - 1:
                return f"❗ Xato: {e}"

    return "❗ Yaratib bo‘lmadi."


# ================= EXPORT =================

def export_text_to_docx(text_content: str, out_path: Path, title: str):
    doc = Document()
    
    # Sahifa chetlari (margins)
    section = doc.sections[0]
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(1.5)
    
    # Asosiy sarlavha – o‘rtada, qora bold, 16 pt
    heading = doc.add_heading(title or "Hujjat", level=1)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    heading_run = heading.runs[0]
    heading_run.bold = True
    heading_run.font.name = "Times New Roman"
    heading_run.font.size = Pt(16)
    
    # Bo‘sh qator qo‘shish
    doc.add_paragraph("")
    
    # Asosiy matnni paragraf-paragraf ajratib qo‘shish
    paragraphs = re.split(r"\n\s*\n", (text_content or "").strip())
    
    for para_text in paragraphs:
        para_text = para_text.strip()
        if not para_text:
            continue
        
        # Har bir bo‘lim sarlavhasini ajratib olish (masalan, "Annotatsiya", "Kirish" va h.k.)
        # Agar qator faqat sarlavha bo‘lsa (masalan, "Kirish" yoki "1. Kirish")
        if re.match(r"^([A-Za-z0-9\-\.\s\(\)‘’]+)$", para_text.strip()) and len(para_text.strip().split()) <= 8:
            # Bu bo‘lim sarlavhasi deb hisoblaymiz
            p = doc.add_heading(para_text.strip(), level=2)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.bold = True
                run.font.name = "Times New Roman"
                run.font.size = Pt(16)
        else:
            # Oddiy paragraf
            p = doc.add_paragraph(para_text)
            p.paragraph_format.line_spacing = 1.5  # 1.5 interval
            p.paragraph_format.first_line_indent = Cm(1.25)  # birinchi qator indent
            p.paragraph_format.space_after = Pt(0)
            
            for run in p.runs:
                run.font.name = "Times New Roman"
                run.font.size = Pt(14)
    
    doc.save(str(out_path))


def export_text_to_pdf(text_content: str, out_path: Path, title: str):
    c = canvas.Canvas(str(out_path), pagesize=A4)
    w, h = A4
    x = 40
    y = h - 50
    c.setFont("Helvetica-Bold", 14)
    c.drawString(x, y, (title or "Academic Document")[:120])
    y -= 28
    c.setFont("Helvetica", 10)

    def wrap_line(s: str, max_chars: int = 95):
        s = s.rstrip()
        if not s:
            return [""]
        if len(s) <= max_chars:
            return [s]
        parts = []
        while len(s) > max_chars:
            cut = s.rfind(" ", 0, max_chars)
            if cut <= 0:
                cut = max_chars
            parts.append(s[:cut])
            s = s[cut:].lstrip()
        if s:
            parts.append(s)
        return parts

    for raw in (text_content or "").splitlines():
        for line in wrap_line(raw, 95):
            if y < 50:
                c.showPage()
                y = h - 50
                c.setFont("Helvetica", 10)
            c.drawString(x, y, line)
            y -= 14

    c.save()


# ================= PLANS =================
def parse_plans(raw: str) -> Dict[str, Dict[str, int]]:
    plans: Dict[str, Dict[str, int]] = {}
    for part in (raw or "").split(","):
        part = part.strip()
        if not part:
            continue
        try:
            name, lim, price = part.split(":")
            name = name.strip().lower()
            plans[name] = {"limit": int(lim), "price": int(price)}
        except Exception:
            continue
    if "free" not in plans:
        plans["free"] = {"limit": SETTINGS.free_daily_limit, "price": 0}
    return plans

PLANS = parse_plans(SETTINGS.plans_raw)


# ================= HELPERS =================
def is_admin(user_id: int) -> bool:
    return user_id in SETTINGS.admin_ids

def normalize_text(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").strip())

async def reset_daily_if_needed(u: User, session: AsyncSession):
    if u.last_reset is None or u.last_reset.date() != now_utc().date():
        u.last_reset = today_utc_date()
        u.daily_used = 0
        await session.commit()

async def upsert_user(session: AsyncSession, tg_id: int, username: str, full_name: str) -> User:
    role = "admin" if is_admin(tg_id) else "user"
    now = now_utc()

    await session.execute(
        sql_text("""
        INSERT INTO users (id, username, full_name, role, plan, daily_limit, daily_used, last_reset, created_at, last_active)
        VALUES (:id, :username, :full_name, :role, :plan, :limit, 0, :today, :now, :now)
        ON CONFLICT(id) DO UPDATE SET
            username=excluded.username,
            full_name=excluded.full_name,
            role=excluded.role,
            last_active=excluded.last_active
        """),
        {
            "id": tg_id,
            "username": username or "",
            "full_name": full_name or "",
            "role": role,
            "plan": "free",
            "limit": SETTINGS.free_daily_limit,
            "today": today_utc_date(),
            "now": now,
        }
    )
    await session.commit()

    res = await session.execute(select(User).where(User.id == tg_id))
    u = res.scalar_one()
    await reset_daily_if_needed(u, session)

    if u.role == "admin":
        u.plan = "admin"
        u.daily_limit = 10**9
        await session.commit()
        return u

    if u.plan in PLANS:
        u.daily_limit = int(PLANS[u.plan]["limit"])
    else:
        u.plan = "free"
        u.daily_limit = SETTINGS.free_daily_limit
    await session.commit()
    return u

async def can_use(u: User, session: AsyncSession) -> Tuple[bool, str]:
    await reset_daily_if_needed(u, session)
    if u.role == "admin":
        return True, ""
    if int(u.daily_used or 0) >= int(u.daily_limit or 0):
        return False, f"❗ Bugungi limit tugadi: {u.daily_used}/{u.daily_limit}\nErtaga (UTC) qayta ochiladi."
    return True, ""

async def increment_usage(u: User, session: AsyncSession):
    if u.role == "admin":
        return
    u.daily_used = int(u.daily_used or 0) + 1
    u.last_active = now_utc()
    await session.commit()


# ===== forced join =====
async def check_required_channels(bot: Bot, user_id: int) -> Tuple[bool, List[str]]:
    if not SETTINGS.required_channels:
        return True, []

    missing = []
    for ch in SETTINGS.required_channels:
        try:
            member = await bot.get_chat_member(chat_id=ch, user_id=user_id)
            status = getattr(member, "status", None)
            if status in ("left", "kicked"):
                missing.append(ch)
        except Exception:
            missing.append(ch)
    return (len(missing) == 0), missing

def kb_join_and_check(missing: List[str]):
    kb = InlineKeyboardBuilder()
    for ch in missing[:5]:
        if ch.startswith("@"):
            kb.row(InlineKeyboardButton(text=f"🔗 Obuna bo‘lish {ch}", url=f"https://t.me/{ch[1:]}"))
        else:
            kb.row(InlineKeyboardButton(text=f"📌 Kanalga obuna bo‘ling: {ch}", callback_data="noop"))
    kb.row(
        InlineKeyboardButton(text="✅ Tekshirish", callback_data="sub:check"),
        InlineKeyboardButton(text="📋 Menyu", callback_data="menu:home")
    )
    return kb.as_markup()


# ===== anti-repeat (in-memory) =====
USER_LAST_PROMPTS: Dict[int, List[str]] = {}

def too_similar(uid: int, new_text: str) -> bool:
    new_tokens = set(re.findall(r"\w+", (new_text or "").lower()))
    if not new_tokens:
        return False
    history = USER_LAST_PROMPTS.get(uid, [])[-3:]
    for old in history:
        old_tokens = set(re.findall(r"\w+", old.lower()))
        if not old_tokens:
            continue
        inter = len(new_tokens & old_tokens)
        union = len(new_tokens | old_tokens)
        if union and (inter / union) > 0.85:
            return True
    return False

def remember_prompt(uid: int, txt: str):
    USER_LAST_PROMPTS.setdefault(uid, []).append(txt[:2000])
    USER_LAST_PROMPTS[uid] = USER_LAST_PROMPTS[uid][-10:]


# ================= Prompt builder =================

def build_prompt(doc_type: str, lang: str, title: str, reqs: str, pages: int) -> str:
    WORDS_PER_PAGE = 220
    target_words = pages * WORDS_PER_PAGE
        # So‘z sonini foiz (%) bilan belgilaymiz
    STRUCTURES = {
        "article": [
            ("Sarlavha", 2),
            ("Annotatsiya", 10),
            ("Kalit so‘zlar", 3),
            ("Kirish", 20),
            ("Adabiyotlar tahlili", 25),
            ("Tadqiqot metodologiyasi", 20),
            ("Natijalar va muhokama", 25),
            ("Xulosa", 15),
            ("Foydalanilgan adabiyotlar", 5),
        ],
        "thesis": [
            ("Sarlavha", 2),
            ("Annotatsiya", 10),
            ("Kalit so‘zlar", 3),
            ("Kirish", 20),
            ("Adabiyotlar tahlili", 25),
            ("Tadqiqot metodologiyasi", 20),
            ("Natijalar", 20),
            ("Muhokama", 15),
            ("Xulosa va takliflar", 15),
            ("Foydalanilgan adabiyotlar", 5),
            ("Ilovalar", 5),
        ],
        "coursework": [
            ("Sarlavha", 2),
            ("Annotatsiya", 10),
            ("Mundarija", 5),
            ("Kirish", 15),
            ("Nazariy qism", 25),
            ("Amaliy tahlil", 25),
            ("Natijalar", 15),
            ("Xulosa", 10),
            ("Foydalanilgan adabiyotlar", 5),
            ("Ilovalar", 5),
        ],
        "diploma": [
            ("Sarlavha", 2),
            ("Annotatsiya (o‘zbek, rus, ingliz tillarida)", 10),
            ("Mundarija", 5),
            ("Kirish", 15),
            ("1-bob. Nazariy asoslar", 25),
            ("2-bob. Tadqiqot metodologiyasi", 20),
            ("3-bob. Amaliy natijalar va tahlil", 30),
            ("Xulosa va takliflar", 15),
            ("Foydalanilgan adabiyotlar", 5),
            ("Ilovalar", 5),
        ],
        "dissertation": [
            ("Sarlavha", 2),
            ("Annotatsiya", 8),
            ("Mundarija", 5),
            ("Kirish", 15),
            ("1-bob. Adabiyotlar tahlili", 25),
            ("2-bob. Tadqiqot metodologiyasi", 20),
            ("3-bob. Tadqiqot natijalari", 25),
            ("4-bob. Tahlil", 20),
            ("5-bob. Muhokama va takliflar", 20),
            ("Xulosa", 10),
            ("Foydalanilgan adabiyotlar", 5),
            ("Ilovalar", 5),
        ],
        "manual": [
            ("Sarlavha", 3),
            ("Annotatsiya", 10),
            ("Mundarija", 5),
            ("Kirish", 15),
            ("Maqsad va vazifalar", 10),
            ("Foydalanish uchun talablar", 15),
            ("Bosqichma-bosqich yo‘riqnoma", 30),
            ("Muammolarni bartaraf etish", 15),
            ("Tez-tez so‘raladigan savollar (FAQ)", 10),
            ("Xulosa", 10),
        ]
    }

    structure_list = STRUCTURES.get(doc_type, STRUCTURES["article"])

    return f"""  
Til: {lang}  
Hujjat turi: {doc_type}  
Mavzu: {title}

QAT’IY TALABLAR:  
- Professional, ilmiy uslubda yozing  
- Har bir paragraf yangi fikr bo‘lsin  
- HECH QACHON takrorlamang! Bitta fikrni ikki marta yozmang  
- Copy-paste qilmang, har bir jumla o‘ziga xos bo‘lsin  
- Jami taxminan {target_words} so‘z bo‘lsin  
- Har bir bo‘limning sarlavhasi bo‘lsin  

TUZILMA (qat’iy rioya qiling):  
{structure}  

Qo‘shimcha talablar:  
{reqs}  

Muhim:  
- Hech qanday izoh yozmang  
- "(X words)" yoki uzunlik haqida gapirmang  
- Faqat toza hujjat matnini yozing  
- Takrorlash — qat’iyan taqiqlanadi! Agar yetarli kontent topolmasangiz, chuqurroq tahlil qiling, yangi misollar keltiring  
""".strip()

# ================= QUEUE =================
class QueueItem:
    def __init__(self, chat_id: int, user_id: int, req_id: int):
        self.chat_id = chat_id
        self.user_id = user_id
        self.req_id = req_id

AI_QUEUE: asyncio.Queue[QueueItem] = asyncio.Queue()
WORKERS: list[asyncio.Task] = []

async def process_request(bot: Bot, item: QueueItem):
        # So‘z sonini foiz (%) bilan belgilaymiz
    STRUCTURES = {
        "article": [
            ("Sarlavha", 2),
            ("Annotatsiya", 10),
            ("Kalit so‘zlar", 3),
            ("Kirish", 20),
            ("Adabiyotlar tahlili", 25),
            ("Tadqiqot metodologiyasi", 20),
            ("Natijalar va muhokama", 25),
            ("Xulosa", 15),
            ("Foydalanilgan adabiyotlar", 5),
        ],
        "thesis": [
            ("Sarlavha", 2),
            ("Annotatsiya", 10),
            ("Kalit so‘zlar", 3),
            ("Kirish", 20),
            ("Adabiyotlar tahlili", 25),
            ("Tadqiqot metodologiyasi", 20),
            ("Natijalar", 20),
            ("Muhokama", 15),
            ("Xulosa va takliflar", 15),
            ("Foydalanilgan adabiyotlar", 5),
            ("Ilovalar", 5),
        ],
        "coursework": [
            ("Sarlavha", 2),
            ("Annotatsiya", 10),
            ("Mundarija", 5),
            ("Kirish", 15),
            ("Nazariy qism", 25),
            ("Amaliy tahlil", 25),
            ("Natijalar", 15),
            ("Xulosa", 10),
            ("Foydalanilgan adabiyotlar", 5),
            ("Ilovalar", 5),
        ],
        "diploma": [
            ("Sarlavha", 2),
            ("Annotatsiya (o‘zbek, rus, ingliz tillarida)", 10),
            ("Mundarija", 5),
            ("Kirish", 15),
            ("1-bob. Nazariy asoslar", 25),
            ("2-bob. Tadqiqot metodologiyasi", 20),
            ("3-bob. Amaliy natijalar va tahlil", 30),
            ("Xulosa va takliflar", 15),
            ("Foydalanilgan adabiyotlar", 5),
            ("Ilovalar", 5),
        ],
        "dissertation": [
            ("Sarlavha", 2),
            ("Annotatsiya", 8),
            ("Mundarija", 5),
            ("Kirish", 15),
            ("1-bob. Adabiyotlar tahlili", 25),
            ("2-bob. Tadqiqot metodologiyasi", 20),
            ("3-bob. Tadqiqot natijalari", 25),
            ("4-bob. Tahlil", 20),
            ("5-bob. Muhokama va takliflar", 20),
            ("Xulosa", 10),
            ("Foydalanilgan adabiyotlar", 5),
            ("Ilovalar", 5),
        ],
        "manual": [
            ("Sarlavha", 3),
            ("Annotatsiya", 10),
            ("Mundarija", 5),
            ("Kirish", 15),
            ("Maqsad va vazifalar", 10),
            ("Foydalanish uchun talablar", 15),
            ("Bosqichma-bosqich yo‘riqnoma", 30),
            ("Muammolarni bartaraf etish", 15),
            ("Tez-tez so‘raladigan savollar (FAQ)", 10),
            ("Xulosa", 10),
        ]
    }
    async with SessionMaker() as session:
        req_res = await session.execute(select(Request).where(Request.id == item.req_id))
        req = req_res.scalar_one_or_none()
        if not req:
            return

        user_res = await session.execute(select(User).where(User.id == item.user_id))
        u = user_res.scalar_one_or_none()
        if not u:
            return

        req.status = "processing"
        await session.commit()

        ok, msg = await can_use(u, session)
        if not ok:
            req.status = "error"
            req.error_text = msg
            await session.commit()
            await bot.send_message(item.chat_id, msg)
            return

        ok_sub, missing = await check_required_channels(bot, item.user_id)
        if not ok_sub:
            req.status = "error"
            req.error_text = "Kanalga obuna talab qilinadi."
            await session.commit()
            await bot.send_message(
                item.chat_id,
                "❗ Botdan foydalanish uchun quyidagi kanal(lar)ga obuna bo‘ling:",
                reply_markup=kb_join_and_check(missing)
            )
            return

        await bot.send_message(item.chat_id, "🚀 Hujjat yaratilmoqda... Bo‘limlar ketma-ket yozilmoqda. Sabr qiling!")

        pages = int(re.sub(r"\D+", "", req.length or "10"))
        total_words = pages * 220  # biroz ko‘proq, chiroyli bo‘lishi uchun

        structure_list = STRUCTURES.get(req.doc_type, STRUCTURES["article"])

        full_text = ""
        progress_messages = []

        previous_sections = ""  # oldingi bo‘limlarni eslab qolish uchun
        previous_messages = []  # LLM kontekst

        for idx, (section_title, base_words) in enumerate(structure_list):
            section_words = int(total_words * base_words / 100)

            status_msg = await bot.send_message(
                item.chat_id,
                f"⏳ {section_title} yozilmoqda... ({idx+1}/{len(structure_list)})"
            )
            progress_messages.append(status_msg.message_id)

            section_prompt = f"""
Til: {req.language.upper()}
Mavzu: {req.title_topic}

HOZIR FAQAT BITTA BO‘LIMNI YOZING: {section_title}

Taxminan {section_words} so‘z, professional ilmiy uslubda.
Qo'shimcha talablar: {req.requirements_text or "Standart akademik uslub"}

OLDINGI BO‘LIMLAR (takrorlamang!): {previous_sections}

QAT’IY QOIDALAR:
- Faqat mazmun yozing. Hech qanday **, ##, #, markdown belgilari ishlatmang.
- Sarlavhani oddiy matn sifatida yozing.
- Hech qanday izoh, "bu bo‘limda..." kabi gap qo‘shmang.
- Oldingi bo‘limlarda yozilgan fikrlarni takrorlamang! Yangi fikrlar keltiring.
- Har bir paragraf yangi va chuqur tahlil bo‘lsin.
""".strip()

            section_text = await llm_generate(section_prompt, section_words, previous_messages)

            if section_text.startswith("❗"):
                await bot.edit_message_text(
                    chat_id=item.chat_id,
                    message_id=status_msg.message_id,
                    text=f"❌ Xato: {section_title} yaratilmadi"
                )
                req.status = "error"
                req.error_text = section_text
                await session.commit()
                return

            # Markdown tozalash
            clean_text = re.sub(r"[\*#]+", "", section_text).strip()

            # Oldingi bo‘limlarga qo‘shish (keyingi bo‘lim takrorlamasin)
            previous_sections += f"\n{section_title}: {clean_text[:500]}..."  # qisqa versiya

            full_text += clean_text + "\n\n"

            await bot.edit_message_text(
                chat_id=item.chat_id,
                message_id=status_msg.message_id,
                text=f"✅ {section_title} tayyor! (~{len(clean_text.split())} so‘z)"
            )
            await asyncio.sleep(1)

        await bot.send_message(item.chat_id, "🔄 Faylga saqlanmoqda...")

        result_dir = Path(SETTINGS.data_dir) / "results"
        result_dir.mkdir(parents=True, exist_ok=True)

        file_id = short_id("res")
        title_clean = re.sub(r"[^\w\s-]", "", req.title_topic or "document")[:50]
        title_clean = re.sub(r"\s+", "_", title_clean.strip())
        out_path = result_dir / f"{file_id}_{title_clean}.docx"

        doc = Document()

        # Sarlavha – markazda, bold, katta
        heading = doc.add_heading(req.title_topic or "UNIX Operatsion Tizimi", level=1)
        heading.alignment = 1
        heading.runs[0].bold = True
        heading.runs[0].font.size = Pt(18)
        heading.runs[0].font.name = "Times New Roman"

        doc.add_paragraph("")

        # Matnni paragraf qilib qo‘shish
        for para in re.split(r"\n\s*\n", full_text.strip()):
            if para.strip():
                p = doc.add_paragraph(para.strip())
                p.paragraph_format.line_spacing = 1.5
                p.paragraph_format.space_after = Pt(6)
                for run in p.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(14)

        doc.save(str(out_path))

        req.status = "done"
        req.result_path = str(out_path)
        req.result_text = full_text[:4000]
        await session.commit()

        await bot.send_document(
            item.chat_id,
            FSInputFile(str(out_path)),
            caption=f"🎉 Tayyor bo‘ldi! #{req.id}\nMavzu: {req.title_topic}\n~{total_words} so‘z | {pages} sahifa"
        )
        await increment_usage(u, session)

        # Progress xabarlarni o‘chirish
        for msg_id in progress_messages:
            try:
                await bot.delete_message(item.chat_id, msg_id)
            except:
                pass

async def worker_loop(bot: Bot, idx: int):
    logger.info("Worker #%d started", idx)
    while True:
        item = await AI_QUEUE.get()
        try:
            await process_request(bot, item)
        except Exception as e:
            logger.exception("Worker error: %s", e)
            try:
                await bot.send_message(item.chat_id, f"❗ Xato yuz berdi: {e}")
            except Exception:
                pass
        finally:
            AI_QUEUE.task_done()

# ================= FSM =================
class DocWizard(StatesGroup):
    doc_type = State()
    language = State()
    title = State()
    requirements = State()
    length = State()
    export_format = State()
    confirm = State()

class PaymentFlow(StatesGroup):
    waiting_screenshot = State()


# ================= KEYBOARDS =================
DOC_TYPES = [
    ("📝 Maqola", "article"),
    ("📌 Tezis", "thesis"),
    ("📚 Kurs ishi", "coursework"),
    ("🎓 Diplom ishi", "diploma"),
    ("📄 Dissertatsiya", "dissertation"),
    ("📑 O‘quv qo‘llanma", "manual"),
]
LANGS = [("uz", "uz"), ("ru", "ru"), ("en", "en")]
LENGTHS = [
    ("5 sahifa", "5"),
    ("10 sahifa", "10"),
    ("15 sahifa", "15"),
    ("20 sahifa", "20"),
    ("25 sahifa", "25"),
]

FORMATS = [("DOCX", "DOCX"), ("PDF", "PDF"), ("TEXT", "TEXT")]

def kb_doc_types():
    kb = InlineKeyboardBuilder()
    for text, val in DOC_TYPES:
        kb.button(text=text, callback_data=f"wiz:doc:{val}")
    kb.adjust(2)
    return kb.as_markup()

def kb_lang():
    kb = InlineKeyboardBuilder()
    for text, val in LANGS:
        kb.button(text=text, callback_data=f"wiz:lang:{val}")
    kb.adjust(3)
    return kb.as_markup()

def kb_length():
    kb = InlineKeyboardBuilder()
    for text, val in LENGTHS:
        kb.button(text=text, callback_data=f"wiz:len:{val}")
    kb.adjust(3)
    return kb.as_markup()

def kb_format():
    kb = InlineKeyboardBuilder()
    for text, val in FORMATS:
        kb.button(text=text, callback_data=f"wiz:fmt:{val}")
    kb.adjust(3)
    return kb.as_markup()

def kb_confirm():
    kb = InlineKeyboardBuilder()
    kb.button(text="✅ Generatsiya", callback_data="wiz:go")
    kb.button(text="❌ Bekor", callback_data="wiz:cancel")
    kb.adjust(2)
    return kb.as_markup()

def kb_main_menu(is_admin_flag: bool):
    kb = InlineKeyboardBuilder()
    kb.button(text="➕ Yangi hujjat", callback_data="menu:new")
    kb.button(text="📄 Oxirgi so‘rovlar", callback_data="menu:last")
    kb.button(text="💳 Tarif / To‘lov", callback_data="menu:buy")
    kb.adjust(2)
    kb.row()
    kb.button(text="ℹ️ Limitim", callback_data="menu:me")
    kb.button(text="📋 Menyu", callback_data="menu:home")
    kb.adjust(2)
    if is_admin_flag:
        kb.row()
        kb.button(text="👑 Admin: Stat", callback_data="admin:stats")
        kb.button(text="👑 Admin: Export CSV", callback_data="admin:exportcsv")
        kb.adjust(2)
    return kb.as_markup()

def kb_plans():
    kb = InlineKeyboardBuilder()
    for name, meta in PLANS.items():
        if name == "free":
            continue
        kb.button(
            text=f"{name.upper()} — {meta['limit']}/kun — {meta['price']} {SETTINGS.currency}",
            callback_data=f"buy:{name}"
        )
    kb.button(text="⬅️ Orqaga", callback_data="menu:home")
    kb.adjust(1)
    return kb.as_markup()

def kb_payment_user(invoice_id: str):
    kb = InlineKeyboardBuilder()
    kb.button(text="✅ To‘lov qildim (skrinni yuboraman)", callback_data=f"pay:done:{invoice_id}")
    kb.button(text="⬅️ Menyu", callback_data="menu:home")
    kb.adjust(1)
    return kb.as_markup()

def kb_payment_admin(invoice_id: str, user_id: int, plan: str, limit: int):
    kb = InlineKeyboardBuilder()
    kb.button(text="✅ Tasdiqlash", callback_data=f"payadm:ok:{invoice_id}:{user_id}:{plan}:{limit}")
    kb.button(text="❌ Rad etish", callback_data=f"payadm:no:{invoice_id}")
    kb.adjust(2)
    return kb.as_markup()


# ================= ROUTER =================
router = Router()


# ================= MENU =================
@router.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext, bot: Bot):
    await state.clear()
    async with SessionMaker() as session:
        try:
            await upsert_user(session, message.from_user.id, message.from_user.username or "", message.from_user.full_name or "")
        except Exception as e:
            await message.answer(f"❗ DB xato: {e}")
            return

    ok, missing = await check_required_channels(bot, message.from_user.id)
    if not ok:
        await message.answer("❗ Botdan foydalanish uchun kanal(lar)ga obuna bo‘ling:", reply_markup=kb_join_and_check(missing))
        return

    await message.answer("Menyu:", reply_markup=kb_main_menu(is_admin(message.from_user.id)))


@router.message(Command("menu"))
async def cmd_menu(message: Message, state: FSMContext, bot: Bot):
    await state.clear()
    ok, missing = await check_required_channels(bot, message.from_user.id)
    if not ok:
        await message.answer("❗ Botdan foydalanish uchun kanal(lar)ga obuna bo‘ling:", reply_markup=kb_join_and_check(missing))
        return
    await message.answer("Menyu:", reply_markup=kb_main_menu(is_admin(message.from_user.id)))


@router.callback_query(F.data == "menu:home")
async def menu_home(cb: CallbackQuery, state: FSMContext):
    await state.clear()
    await cb.message.answer("Menyu:", reply_markup=kb_main_menu(is_admin(cb.from_user.id)))
    await cb.answer()


@router.callback_query(F.data == "sub:check")
async def sub_check(cb: CallbackQuery, bot: Bot):
    ok, missing = await check_required_channels(bot, cb.from_user.id)
    if ok:
        await cb.message.answer("✅ Obuna tasdiqlandi. Menyu:", reply_markup=kb_main_menu(is_admin(cb.from_user.id)))
    else:
        await cb.message.answer("❗ Hali ham obuna topilmadi. Qayta tekshiring:", reply_markup=kb_join_and_check(missing))
    await cb.answer()


@router.callback_query(F.data == "menu:me")
async def menu_me(cb: CallbackQuery):
    async with SessionMaker() as session:
        res = await session.execute(select(User).where(User.id == cb.from_user.id))
        u = res.scalar_one_or_none()
    if not u:
        await cb.message.answer("❗ User topilmadi. /start qiling.")
        await cb.answer()
        return
    await cb.message.answer(
        "👤 Profil:\n"
        f"• Plan: {u.plan}\n"
        f"• Limit: {u.daily_used}/{u.daily_limit}\n"
        f"• Role: {u.role}\n"
    )
    await cb.answer()


@router.callback_query(F.data == "menu:last")
async def menu_last(cb: CallbackQuery):
    async with SessionMaker() as session:
        res = await session.execute(
            select(Request).where(Request.user_id == cb.from_user.id).order_by(Request.id.desc()).limit(8)
        )
        rows = res.scalars().all()

    if not rows:
        await cb.message.answer("Hali so‘rov yo‘q. ➕ Yangi hujjat yarating.")
    else:
        txt = ["📄 Oxirgi so‘rovlar:"]
        for r in rows:
            txt.append(f"#{r.id} | {r.doc_type} | {r.language} | {r.export_format} | {r.status} | {r.title_topic[:40]}")
        await cb.message.answer("\n".join(txt))
    await cb.answer()


# ================= BUY / PAYMENT =================
@router.callback_query(F.data == "menu:buy")
async def menu_buy(cb: CallbackQuery):
    lines = ["💳 Tariflar:"]
    for name, meta in PLANS.items():
        if name == "free":
            continue
        lines.append(f"• {name.upper()}: {meta['limit']}/kun — {meta['price']} {SETTINGS.currency}")
    lines.append("\nTarif tanlang (manual to‘lov — admin tasdiqlaydi):")
    await cb.message.answer("\n".join(lines), reply_markup=kb_plans())
    await cb.answer()


@router.callback_query(F.data.startswith("buy:"))
async def buy_plan(cb: CallbackQuery):
    plan = cb.data.split(":", 1)[1].strip().lower()
    if plan not in PLANS or plan == "free":
        await cb.message.answer("❗ Noto‘g‘ri tarif.")
        await cb.answer()
        return

    meta = PLANS[plan]
    invoice_id = short_id("inv")

    async with SessionMaker() as session:
        await upsert_user(session, cb.from_user.id, cb.from_user.username or "", cb.from_user.full_name or "")

        pay = Payment(
            user_id=cb.from_user.id,
            invoice_id=invoice_id,
            plan=plan,
            amount=int(meta["price"]),
            currency=SETTINGS.currency,
            status="pending",
            note="",
            created_at=now_utc(),
        )
        session.add(pay)
        try:
            await session.commit()
        except (IntegrityError, OperationalError) as e:
            await session.rollback()
            await cb.message.answer(f"❗ DB xato (rollback): {e}")
            await cb.answer()
            return

    await cb.message.answer(
        "✅ To‘lov yaratildi.\n\n"
        f"Invoice: `{invoice_id}`\n"
        f"Tarif: {plan.upper()} ({meta['limit']}/kun)\n"
        f"Summa: {meta['price']} {SETTINGS.currency}\n\n"
        "To‘lovni qiling va skrinshtotni yuboring.\n"
        "So‘ng pastdagi tugmani bosing:",
        parse_mode="Markdown",
        reply_markup=kb_payment_user(invoice_id)
    )
    await cb.answer()


@router.callback_query(F.data.startswith("pay:done:"))
async def pay_done(cb: CallbackQuery, state: FSMContext):
    invoice_id = cb.data.split(":", 2)[2]
    await state.update_data(invoice_id=invoice_id)
    await state.set_state(PaymentFlow.waiting_screenshot)
    await cb.message.answer("📷 To‘lov skrinshtotini yuboring.")
    await cb.answer()


@router.message(PaymentFlow.waiting_screenshot)
async def pay_screenshot(message: Message, state: FSMContext, bot: Bot):
    data = await state.get_data()
    invoice_id = data.get("invoice_id")
    if not invoice_id:
        await state.clear()
        await message.answer("❗ Invoice topilmadi. /menu → Tarif.")
        return

    if not (message.photo or message.document):
        await message.answer("❗ Skrin rasm yoki fayl bo‘lishi kerak. Qayta yuboring.")
        return

    async with SessionMaker() as session:
        res = await session.execute(select(Payment).where(Payment.invoice_id == invoice_id))
        pay = res.scalar_one_or_none()
        if not pay or pay.user_id != message.from_user.id:
            await message.answer("❗ To‘lov topilmadi yoki sizga tegishli emas.")
            await state.clear()
            return

        if pay.status != "pending":
            await message.answer(f"ℹ️ Bu invoice holati: {pay.status}")
            await state.clear()
            return

        pay.note = "User submitted screenshot"
        await session.commit()

        limit = PLANS.get(pay.plan, {"limit": SETTINGS.free_daily_limit})["limit"]
        admin_text = (
            "👑 PAYMENT REVIEW\n"
            f"User: {message.from_user.id} (@{message.from_user.username or ''})\n"
            f"Invoice: {pay.invoice_id}\n"
            f"Plan: {pay.plan.upper()} (limit {limit}/kun)\n"
            f"Amount: {pay.amount} {pay.currency}\n"
            "✅ Tasdiqlash yoki ❌ rad etish:"
        )
        for adm in SETTINGS.admin_ids:
            try:
                await bot.send_message(
                    adm,
                    admin_text,
                    reply_markup=kb_payment_admin(pay.invoice_id, pay.user_id, pay.plan, int(limit))
                )
                try:
                    await message.forward(adm)
                except Exception:
                    pass
            except Exception:
                pass

    await message.answer("✅ Yuborildi. Admin ko‘rib chiqadi.")
    await state.clear()


@router.callback_query(F.data.startswith("payadm:ok:"))
async def pay_admin_ok(cb: CallbackQuery):
    if not is_admin(cb.from_user.id):
        await cb.answer("Ruxsat yo‘q", show_alert=True)
        return

    parts = cb.data.split(":")
    if len(parts) < 7:
        await cb.answer("Callback xato", show_alert=True)
        return

    invoice_id = parts[2]
    user_id = int(parts[3])
    plan = parts[4].lower()
    limit = int(parts[5])

    async with SessionMaker() as session:
        pay_res = await session.execute(select(Payment).where(Payment.invoice_id == invoice_id))
        pay = pay_res.scalar_one_or_none()
        if not pay or pay.status != "pending":
            await cb.message.answer("ℹ️ To‘lov topilmadi yoki ko‘rib chiqilgan.")
            await cb.answer()
            return

        pay.status = "approved"
        await session.commit()

        ures = await session.execute(select(User).where(User.id == user_id))
        u = ures.scalar_one_or_none()
        if u:
            u.plan = plan
            u.daily_limit = limit
            await session.commit()

    await cb.message.answer(f"✅ Tasdiqlandi: {invoice_id} -> user {user_id} plan={plan} limit={limit}/kun")
    await cb.answer()

    try:
        await cb.bot.send_message(user_id, f"✅ To‘lov tasdiqlandi!\nPlan: {plan.upper()}\nLimit: {limit}/kun\n/menu")
    except Exception:
        pass


@router.callback_query(F.data.startswith("payadm:no:"))
async def pay_admin_no(cb: CallbackQuery):
    if not is_admin(cb.from_user.id):
        await cb.answer("Ruxsat yo‘q", show_alert=True)
        return

    invoice_id = cb.data.split(":")[2]

    async with SessionMaker() as session:
        pay_res = await session.execute(select(Payment).where(Payment.invoice_id == invoice_id))
        pay = pay_res.scalar_one_or_none()
        if not pay or pay.status != "pending":
            await cb.message.answer("ℹ️ To‘lov topilmadi yoki ko‘rib chiqilgan.")
            await cb.answer()
            return
        pay.status = "denied"
        user_id = pay.user_id
        await session.commit()

    await cb.message.answer(f"❌ Rad etildi: {invoice_id}")
    await cb.answer()

    try:
        await cb.bot.send_message(user_id, f"❌ To‘lov rad etildi. Invoice: {invoice_id}\n/menu → Tarif")
    except Exception:
        pass


# ================= WIZARD =================
@router.callback_query(F.data == "menu:new")
async def menu_new(cb: CallbackQuery, state: FSMContext):
    await state.set_state(DocWizard.doc_type)
    await cb.message.answer("Hujjat turini tanlang:", reply_markup=kb_doc_types())
    await cb.answer()


@router.callback_query(F.data.startswith("wiz:doc:"))
async def wiz_doc(cb: CallbackQuery, state: FSMContext):
    val = cb.data.split(":", 2)[2]
    await state.update_data(doc_type=val)
    await state.set_state(DocWizard.language)
    await cb.message.answer("Tilni tanlang:", reply_markup=kb_lang())
    await cb.answer()


@router.callback_query(F.data.startswith("wiz:lang:"))
async def wiz_lang(cb: CallbackQuery, state: FSMContext):
    val = cb.data.split(":", 2)[2]
    await state.update_data(language=val)
    await state.set_state(DocWizard.title)
    await cb.message.answer("Mavzu/sarlavhani yuboring:")
    await cb.answer()


@router.message(DocWizard.title)
async def wiz_title(message: Message, state: FSMContext):
    title = normalize_text(message.text or "")
    if len(title) < 3:
        await message.answer("Mavzu juda qisqa. Qayta yozing.")
        return
    await state.update_data(title_topic=title)
    await state.set_state(DocWizard.requirements)
    await message.answer("Talablar/izohlar. Agar yo‘q bo‘lsa: `standart` deb yuboring.")


@router.message(DocWizard.requirements)
async def wiz_requirements(message: Message, state: FSMContext):
    reqs = (message.text or "").strip()
    if reqs.lower() == "standart":
        reqs = "Standart akademik tuzilma (IMRAD), sarlavhali bo‘limlar, plagiatsiz."
    await state.update_data(requirements_text=reqs)
    await state.set_state(DocWizard.length)
    await message.answer("Hajmni tanlang:", reply_markup=kb_length())


@router.callback_query(F.data.startswith("wiz:len:"))
async def wiz_len(cb: CallbackQuery, state: FSMContext):
    val = cb.data.split(":", 2)[2]
    await state.update_data(length=val)
    await state.set_state(DocWizard.export_format)
    await cb.message.answer("Formatni tanlang:", reply_markup=kb_format())
    await cb.answer()


@router.callback_query(F.data.startswith("wiz:cite:"))
async def wiz_cite(cb: CallbackQuery, state: FSMContext):
    val = cb.data.split(":", 2)[2]
    await state.update_data(citation_style=val)
    await state.set_state(DocWizard.export_format)
    await cb.message.answer("Formatni tanlang:", reply_markup=kb_format())
    await cb.answer()


@router.callback_query(F.data.startswith("wiz:fmt:"))
async def wiz_fmt(cb: CallbackQuery, state: FSMContext):
    val = cb.data.split(":", 2)[2]
    await state.update_data(export_format=val)
    await state.set_state(DocWizard.confirm)

    data = await state.get_data()
    preview = (
        "✅ So‘rov:\n"
        f"• Turi: {data.get('doc_type')}\n"
        f"• Til: {data.get('language')}\n"
        f"• Hajm: {data.get('length')}\n"
        f"• Format: {data.get('export_format')}\n"
        f"• Mavzu: {data.get('title_topic')}\n\n"
        "Davom etamizmi?"
    )
    await cb.message.answer(preview, reply_markup=kb_confirm())
    await cb.answer()


@router.callback_query(F.data == "wiz:cancel")
async def wiz_cancel(cb: CallbackQuery, state: FSMContext):
    await state.clear()
    await cb.message.answer("Bekor qilindi. Menyu:", reply_markup=kb_main_menu(is_admin(cb.from_user.id)))
    await cb.answer()


@router.callback_query(F.data == "wiz:go")
async def wiz_go(cb: CallbackQuery, state: FSMContext, bot: Bot):
    data = await state.get_data()
    await state.clear()

    ok_sub, missing = await check_required_channels(bot, cb.from_user.id)
    if not ok_sub:
        await cb.message.answer("❗ Kanalga obuna bo‘ling:", reply_markup=kb_join_and_check(missing))
        await cb.answer()
        return

    async with SessionMaker() as session:
        try:
            u = await upsert_user(session, cb.from_user.id, cb.from_user.username or "", cb.from_user.full_name or "")
        except Exception as e:
            await cb.message.answer(f"❗ DB xato: {e}")
            await cb.answer()
            return

        if too_similar(cb.from_user.id, (data.get("title_topic") or "") + " " + (data.get("requirements_text") or "")):
            await cb.message.answer("⚠️ So‘rov avvalgiga juda o‘xshaydi. Davom etdim ✅")

        req = Request(
            user_id=u.id,
            doc_type=data.get("doc_type", "article"),
            language=data.get("language", "uz"),
            title_topic=data.get("title_topic", ""),
            requirements_text=data.get("requirements_text", ""),
            citation_style=data.get("citation_style", "GOST"),
            length=data.get("length", "standard"),
            export_format=data.get("export_format", "DOCX"),
            status="queued",
            meta_json={"wizard": True},
            created_at=now_utc(),
        )
        session.add(req)
        try:
            await session.commit()
            await session.refresh(req)
        except (IntegrityError, OperationalError) as e:
            await session.rollback()
            await cb.message.answer(f"❗ DB xato (rollback): {e}")
            await cb.answer()
            return

    await AI_QUEUE.put(QueueItem(chat_id=cb.message.chat.id, user_id=cb.from_user.id, req_id=req.id))
    await cb.message.answer(f"📥 Qabul qilindi. ID: #{req.id}\nNatija tayyor bo‘lganda yuboraman.")
    await cb.answer()


# ================= ADMIN =================
@router.callback_query(F.data == "admin:stats")
async def admin_stats(cb: CallbackQuery):
    if not is_admin(cb.from_user.id):
        await cb.answer("Ruxsat yo‘q", show_alert=True)
        return

    async with SessionMaker() as session:
        users_cnt = (await session.execute(sql_text("SELECT COUNT(*) FROM users"))).scalar_one()
        req_cnt = (await session.execute(sql_text("SELECT COUNT(*) FROM requests"))).scalar_one()
        done_cnt = (await session.execute(sql_text("SELECT COUNT(*) FROM requests WHERE status='done'"))).scalar_one()
        pay_cnt = (await session.execute(sql_text("SELECT COUNT(*) FROM payments"))).scalar_one()
        pend_pay = (await session.execute(sql_text("SELECT COUNT(*) FROM payments WHERE status='pending'"))).scalar_one()
        qsize = AI_QUEUE.qsize()

    await cb.message.answer(
        "👑 Admin Stat:\n"
        f"• Users: {users_cnt}\n"
        f"• Requests: {req_cnt}\n"
        f"• Done: {done_cnt}\n"
        f"• Payments: {pay_cnt} (pending {pend_pay})\n"
        f"• Queue: {qsize}\n"
        f"• Model: {LLM_MODEL}\n"
        f"• Base URL: {SETTINGS.deepseek_base_url}"
    )
    await cb.answer()


@router.callback_query(F.data == "admin:exportcsv")
async def admin_export_csv(cb: CallbackQuery):
    if not is_admin(cb.from_user.id):
        await cb.answer("Ruxsat yo‘q", show_alert=True)
        return

    out_dir = Path(SETTINGS.data_dir) / "admin_exports"
    out_dir.mkdir(parents=True, exist_ok=True)
    fn = out_dir / f"requests_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"

    async with SessionMaker() as session:
        res = await session.execute(select(Request).order_by(Request.id.desc()).limit(2000))
        rows = res.scalars().all()

    with open(fn, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["id", "user_id", "doc_type", "language", "title_topic", "export_format", "status", "created_at"])
        for r in rows:
            w.writerow([r.id, r.user_id, r.doc_type, r.language, (r.title_topic or "")[:120], r.export_format, r.status, str(r.created_at)])

    await cb.message.answer_document(FSInputFile(str(fn)))
    await cb.answer()


@router.message(Command("setplan"))
async def admin_setplan(message: Message):
    if not is_admin(message.from_user.id):
        await message.answer("Ruxsat yo‘q.")
        return
    parts = (message.text or "").split()
    if len(parts) != 3 or not parts[1].isdigit():
        await message.answer("Foydalanish: /setplan USER_ID plan")
        return
    uid = int(parts[1])
    plan = parts[2].strip().lower()
    if plan not in PLANS and plan != "free":
        await message.answer(f"Plan noto‘g‘ri. Bor: {', '.join(PLANS.keys())}")
        return

    async with SessionMaker() as session:
        await upsert_user(session, uid, "", "")
        res = await session.execute(select(User).where(User.id == uid))
        u = res.scalar_one()
        u.plan = plan
        u.daily_limit = int(PLANS.get(plan, {"limit": SETTINGS.free_daily_limit})["limit"])
        await session.commit()

    await message.answer(f"✅ User {uid} plan={plan} limit={PLANS.get(plan, {'limit': SETTINGS.free_daily_limit})['limit']}/kun")


@router.message(Command("setlimit"))
async def admin_setlimit(message: Message):
    if not is_admin(message.from_user.id):
        await message.answer("Ruxsat yo‘q.")
        return
    parts = (message.text or "").split()
    if len(parts) != 3 or not parts[1].isdigit() or not parts[2].isdigit():
        await message.answer("Foydalanish: /setlimit USER_ID LIMIT")
        return
    uid = int(parts[1])
    lim = int(parts[2])

    async with SessionMaker() as session:
        await upsert_user(session, uid, "", "")
        res = await session.execute(select(User).where(User.id == uid))
        u = res.scalar_one()
        u.daily_limit = lim
        await session.commit()

    await message.answer(f"✅ User {uid} daily_limit = {lim}")


# ================= QUICK MODE =================
@router.message(F.text)
async def any_text(message: Message, bot: Bot):
    if (message.text or "").startswith("/"):
        return

    ok_sub, missing = await check_required_channels(bot, message.from_user.id)
    if not ok_sub:
        await message.answer("❗ Kanalga obuna bo‘ling:", reply_markup=kb_join_and_check(missing))
        return

    txt = (message.text or "").strip()
    if len(txt) < 3:
        return

    if too_similar(message.from_user.id, txt):
        await message.answer("⚠️ So‘rov avvalgiga o‘xshaydi. Davom etdim ✅")

    async with SessionMaker() as session:
        try:
            u = await upsert_user(session, message.from_user.id, message.from_user.username or "", message.from_user.full_name or "")
        except Exception as e:
            await message.answer(f"❗ DB xato: {e}")
            return

        ok, msg = await can_use(u, session)
        if not ok:
            await message.answer(msg)
            return

        req = Request(
            user_id=u.id,
            doc_type="article",
            language="uz",
            title_topic=normalize_text(txt)[:200],
            requirements_text="Standart akademik tuzilma (IMRAD), sarlavhali bo‘limlar, plagiatsiz.",
            citation_style="GOST",
            length="standard",
            export_format="DOCX",
            status="queued",
            meta_json={"quick_mode": True},
            created_at=now_utc(),
        )
        session.add(req)
        try:
            await session.commit()
            await session.refresh(req)
        except (IntegrityError, OperationalError) as e:
            await session.rollback()
            await message.answer(f"❗ DB xato (rollback): {e}")
            return

    remember_prompt(message.from_user.id, txt)
    await AI_QUEUE.put(QueueItem(chat_id=message.chat.id, user_id=message.from_user.id, req_id=req.id))
    await message.answer(f"📥 Qabul qilindi. ID: #{req.id}\nNatija tayyor bo‘lganda yuboraman.")


# ================= STARTUP / MAIN =================
async def on_startup(bot: Bot):
    try:
        await bot.delete_webhook(drop_pending_updates=True)
    except Exception as e:
        logger.warning("delete_webhook failed: %s", e)

    await init_db()

    for i in range(max(1, SETTINGS.queue_concurrency)):
        WORKERS.append(asyncio.create_task(worker_loop(bot, i + 1)))

    logger.info("Bot started. DeepSeek model=%s base_url=%s", LLM_MODEL, SETTINGS.deepseek_base_url)


async def main():
    bot = Bot(token=SETTINGS.bot_token)
    dp = Dispatcher(storage=MemoryStorage())
    dp.include_router(router)

    await on_startup(bot)
    await dp.start_polling(bot)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        print("Stopped.")