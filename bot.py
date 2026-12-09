import asyncio
import io
import json
import logging
import math
import os
import random
import re
import sqlite3
from dataclasses import dataclass

from aiogram import Bot, Dispatcher, F, Router
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.filters import Command, CommandStart, StateFilter
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    LabeledPrice,
    Message,
    PollAnswer,
    PreCheckoutQuery,
)
from docx import Document
from dotenv import load_dotenv
from pypdf import PdfReader

load_dotenv()

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
logger = logging.getLogger(__name__)

router = Router()

DB_PATH = os.getenv("DB_PATH", "quiz.db")
ADMIN_ID = int(os.getenv("ADMIN_ID", "0") or "0")
CARD_NUMBER = os.getenv("CARD_NUMBER", "8600 ** ** 0000").strip()
CARD_HOLDER = os.getenv("CARD_HOLDER", "Karta egasi ko‘rsatilmagan").strip()
PAYMENT_PROVIDER_TOKEN = os.getenv("PAYMENT_PROVIDER_TOKEN", "").strip()
PAYMENT_CURRENCY = os.getenv("PAYMENT_CURRENCY", "UZS").strip()

BLOCK_SIZE = 50
PRICE_PER_BLOCK = 5_000

SUPPORTED_EXTENSIONS = (".txt", ".docx", ".pdf")
MAX_QUESTION_LEN = 300
MAX_OPTION_LEN = 100
MAX_OPTIONS_COUNT = 10
MIN_OPTIONS_COUNT = 2
CORRECT_PREFIX_CHARS = ("#", "*", "✅", "✔", "✓")


@dataclass(frozen=True)
class QuestionItem:
    question: str
    options: list[str]
    correct_index: int


class UploadStates(StatesGroup):
    waiting_receipt = State()


class Database:
    """SQLite orqali test to'plamlari, bloklar, to'lovlar va sessiyalarni boshqaradi."""

    def __init__(self, db_path: str) -> None:
        self.db_path = db_path
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        return conn

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS users (
                    user_id INTEGER PRIMARY KEY,
                    username TEXT,
                    full_name TEXT,
                    shuffle_enabled INTEGER NOT NULL DEFAULT 1,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );

                CREATE TABLE IF NOT EXISTS test_sets (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    owner_id INTEGER NOT NULL,
                    title TEXT NOT NULL,
                    total_questions INTEGER NOT NULL,
                    blocks_count INTEGER NOT NULL,
                    full_price INTEGER NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );

                CREATE TABLE IF NOT EXISTS questions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    test_set_id INTEGER NOT NULL,
                    q_index INTEGER NOT NULL,
                    question_text TEXT NOT NULL,
                    options_json TEXT NOT NULL,
                    correct_index INTEGER NOT NULL,
                    FOREIGN KEY (test_set_id) REFERENCES test_sets(id) ON DELETE CASCADE
                );

                CREATE TABLE IF NOT EXISTS unlocked_blocks (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    user_id INTEGER NOT NULL,
                    test_set_id INTEGER NOT NULL,
                    block_num INTEGER NOT NULL,
                    UNIQUE(user_id, test_set_id, block_num)
                );

                CREATE TABLE IF NOT EXISTS payment_requests (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    user_id INTEGER NOT NULL,
                    test_set_id INTEGER NOT NULL,
                    block_num INTEGER NOT NULL,
                    amount INTEGER NOT NULL,
                    method TEXT NOT NULL DEFAULT 'card',
                    receipt_file_id TEXT,
                    receipt_type TEXT,
                    status TEXT NOT NULL DEFAULT 'pending',
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );

                CREATE TABLE IF NOT EXISTS quiz_sessions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    chat_id INTEGER NOT NULL,
                    user_id INTEGER NOT NULL,
                    test_set_id INTEGER NOT NULL,
                    block_num INTEGER NOT NULL,
                    question_ids_json TEXT NOT NULL,
                    current_idx INTEGER NOT NULL DEFAULT 0,
                    score INTEGER NOT NULL DEFAULT 0,
                    shuffle_enabled INTEGER NOT NULL DEFAULT 1,
                    status TEXT NOT NULL DEFAULT 'active'
                );

                CREATE TABLE IF NOT EXISTS active_polls (
                    poll_id TEXT PRIMARY KEY,
                    session_id INTEGER NOT NULL,
                    question_idx INTEGER NOT NULL,
                    correct_index INTEGER NOT NULL,
                    FOREIGN KEY (session_id) REFERENCES quiz_sessions(id) ON DELETE CASCADE
                );
                """
            )

    def ensure_user(self, user_id: int, username: str | None, full_name: str | None) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO users (user_id, username, full_name)
                VALUES (?, ?, ?)
                ON CONFLICT(user_id) DO UPDATE SET
                    username = excluded.username,
                    full_name = excluded.full_name
                """,
                (user_id, username or "", full_name or ""),
            )

    def get_shuffle(self, user_id: int) -> bool:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT shuffle_enabled FROM users WHERE user_id = ?", (user_id,)
            ).fetchone()
            return bool(row["shuffle_enabled"]) if row else True

    def toggle_shuffle(self, user_id: int) -> bool:
        current = self.get_shuffle(user_id)
        new_val = 0 if current else 1
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO users (user_id, shuffle_enabled)
                VALUES (?, ?)
                ON CONFLICT(user_id) DO UPDATE SET shuffle_enabled = excluded.shuffle_enabled
                """,
                (user_id, new_val),
            )
        return bool(new_val)

    def create_test_set(
        self, owner_id: int, title: str, parsed_questions: list[QuestionItem]
    ) -> int:
        total = len(parsed_questions)
        blocks_count = max(1, math.ceil(total / BLOCK_SIZE))
        full_price = blocks_count * PRICE_PER_BLOCK

        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO test_sets (owner_id, title, total_questions, blocks_count, full_price)
                VALUES (?, ?, ?, ?, ?)
                """,
                (owner_id, title, total, blocks_count, full_price),
            )
            test_set_id = int(cur.lastrowid)

            for idx, q in enumerate(parsed_questions):
                conn.execute(
                    """
                    INSERT INTO questions (test_set_id, q_index, question_text, options_json, correct_index)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (
                        test_set_id,
                        idx,
                        q.question,
                        json.dumps(q.options, ensure_ascii=False),
                        q.correct_index,
                    ),
                )
        return test_set_id

    def get_test_set(self, test_set_id: int) -> sqlite3.Row | None:
        with self._connect() as conn:
            return conn.execute(
                "SELECT * FROM test_sets WHERE id = ?", (test_set_id,)
            ).fetchone()

    def get_user_test_sets(self, user_id: int, limit: int = 10) -> list[sqlite3.Row]:
        with self._connect() as conn:
            return conn.execute(
                "SELECT * FROM test_sets WHERE owner_id = ? ORDER BY id DESC LIMIT ?",
                (user_id, limit),
            ).fetchall()

    def get_questions_for_scope(self, test_set_id: int, block_num: int) -> list[sqlite3.Row]:
        with self._connect() as conn:
            if block_num == 0:
                return conn.execute(
                    "SELECT * FROM questions WHERE test_set_id = ? ORDER BY q_index ASC",
                    (test_set_id,),
                ).fetchall()

            start_idx = (block_num - 1) * BLOCK_SIZE
            end_idx = start_idx + BLOCK_SIZE
            return conn.execute(
                """
                SELECT * FROM questions
                WHERE test_set_id = ? AND q_index >= ? AND q_index < ?
                ORDER BY q_index ASC
                """,
                (test_set_id, start_idx, end_idx),
            ).fetchall()

    def is_block_unlocked(self, user_id: int, test_set_id: int, block_num: int) -> bool:
        if ADMIN_ID and user_id == ADMIN_ID:
            return True

        test_set = self.get_test_set(test_set_id)
        if not test_set:
            return False

        blocks_count = int(test_set["blocks_count"])
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT block_num FROM unlocked_blocks WHERE user_id = ? AND test_set_id = ?",
                (user_id, test_set_id),
            ).fetchall()
            unlocked_set = {int(r["block_num"]) for r in rows}

        if 0 in unlocked_set or len(unlocked_set) >= blocks_count:
            return True

        if block_num == 0:
            return len(unlocked_set) >= blocks_count

        return block_num in unlocked_set

    def get_unpaid_blocks(self, user_id: int, test_set_id: int, block_num: int) -> list[int]:
        if ADMIN_ID and user_id == ADMIN_ID:
            return []

        test_set = self.get_test_set(test_set_id)
        if not test_set:
            return []
        blocks_count = int(test_set["blocks_count"])

        with self._connect() as conn:
            rows = conn.execute(
                "SELECT block_num FROM unlocked_blocks WHERE user_id = ? AND test_set_id = ?",
                (user_id, test_set_id),
            ).fetchall()
            unlocked_set = {int(r["block_num"]) for r in rows}

        if 0 in unlocked_set:
            return []

        if block_num == 0:
            return [b for b in range(1, blocks_count + 1) if b not in unlocked_set]

        return [] if block_num in unlocked_set else [block_num]

    def unlock_blocks(self, user_id: int, test_set_id: int, block_num: int) -> None:
        test_set = self.get_test_set(test_set_id)
        if not test_set:
            return
        blocks_count = int(test_set["blocks_count"])
        targets = list(range(1, blocks_count + 1)) if block_num == 0 else [block_num]

        with self._connect() as conn:
            for b in targets:
                conn.execute(
                    """
                    INSERT OR IGNORE INTO unlocked_blocks (user_id, test_set_id, block_num)
                    VALUES (?, ?, ?)
                    """,
                    (user_id, test_set_id, b),
                )

    def create_payment_request(
        self,
        user_id: int,
        test_set_id: int,
        block_num: int,
        amount: int,
        method: str = "card",
        status: str = "pending",
    ) -> int:
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO payment_requests (user_id, test_set_id, block_num, amount, method, status)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (user_id, test_set_id, block_num, amount, method, status),
            )
            return int(cur.lastrowid)

    def attach_receipt(self, req_id: int, file_id: str, receipt_type: str) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE payment_requests
                SET receipt_file_id = ?, receipt_type = ?
                WHERE id = ?
                """,
                (file_id, receipt_type, req_id),
            )

    def get_payment_request(self, req_id: int) -> sqlite3.Row | None:
        with self._connect() as conn:
            return conn.execute(
                "SELECT * FROM payment_requests WHERE id = ?", (req_id,)
            ).fetchone()

    def set_payment_status(self, req_id: int, status: str) -> None:
        with self._connect() as conn:
            conn.execute(
                "UPDATE payment_requests SET status = ? WHERE id = ?", (status, req_id)
            )

    def create_quiz_session(
        self,
        chat_id: int,
        user_id: int,
        test_set_id: int,
        block_num: int,
        question_ids: list[int],
        shuffle_enabled: bool,
    ) -> int:
        with self._connect() as conn:
            conn.execute(
                "UPDATE quiz_sessions SET status = 'finished' WHERE chat_id = ? AND status = 'active'",
                (chat_id,),
            )
            cur = conn.execute(
                """
                INSERT INTO quiz_sessions
                    (chat_id, user_id, test_set_id, block_num, question_ids_json, current_idx, score, shuffle_enabled, status)
                VALUES (?, ?, ?, ?, ?, 0, 0, ?, 'active')
                """,
                (
                    chat_id,
                    user_id,
                    test_set_id,
                    block_num,
                    json.dumps(question_ids),
                    1 if shuffle_enabled else 0,
                ),
            )
            return int(cur.lastrowid)

    def get_active_session_for_chat(self, chat_id: int) -> sqlite3.Row | None:
        with self._connect() as conn:
            return conn.execute(
                "SELECT * FROM quiz_sessions WHERE chat_id = ? AND status = 'active' ORDER BY id DESC LIMIT 1",
                (chat_id,),
            ).fetchone()

    def get_session(self, session_id: int) -> sqlite3.Row | None:
        with self._connect() as conn:
            return conn.execute(
                "SELECT * FROM quiz_sessions WHERE id = ?", (session_id,)
            ).fetchone()

    def finish_session(self, session_id: int) -> None:
        with self._connect() as conn:
            conn.execute(
                "UPDATE quiz_sessions SET status = 'finished' WHERE id = ?", (session_id,)
            )
            conn.execute("DELETE FROM active_polls WHERE session_id = ?", (session_id,))

    def register_poll(
        self, poll_id: str, session_id: int, question_idx: int, correct_index: int
    ) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM active_polls WHERE session_id = ?", (session_id,))
            conn.execute(
                """
                INSERT OR REPLACE INTO active_polls (poll_id, session_id, question_idx, correct_index)
                VALUES (?, ?, ?, ?)
                """,
                (poll_id, session_id, question_idx, correct_index),
            )

    def get_poll_info(self, poll_id: str) -> sqlite3.Row | None:
        with self._connect() as conn:
            return conn.execute(
                "SELECT * FROM active_polls WHERE poll_id = ?", (poll_id,)
            ).fetchone()

    def advance_session(self, session_id: int, add_score: int) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE quiz_sessions
                SET current_idx = current_idx + 1, score = score + ?
                WHERE id = ?
                """,
                (add_score, session_id),
            )


db = Database(DB_PATH)


def _normalize_line_breaks(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n")


def _clean_multiline_piece(piece: str) -> str:
    lines = [line.strip() for line in piece.splitlines() if line.strip()]
    return " ".join(lines).strip()


def _strip_leading_marker(text: str) -> tuple[bool, str]:
    cleaned = text.strip()
    for marker in CORRECT_PREFIX_CHARS:
        if cleaned.startswith(marker):
            return True, cleaned[len(marker) :].strip()
    return False, cleaned


def _parse_plus_equals_format(cleaned_text: str) -> list[QuestionItem]:
    if "++++" not in cleaned_text or "====" not in cleaned_text:
        return []

    questions: list[QuestionItem] = []
    for block in cleaned_text.split("++++"):
        parts = [p.strip() for p in block.split("====") if p.strip()]
        if len(parts) < MIN_OPTIONS_COUNT + 1:
            continue

        question_text = _clean_multiline_piece(parts[0])
        question_text = re.sub(r"^\d+[\).]\s*", "", question_text).strip()

        options: list[str] = []
        correct_index: int | None = None

        for raw_opt in parts[1:]:
            opt_text = _clean_multiline_piece(raw_opt)
            if not opt_text:
                continue

            is_correct, opt_clean = _strip_leading_marker(opt_text)
            opt_clean = opt_clean[:MAX_OPTION_LEN].strip()
            if not opt_clean:
                continue

            if is_correct and correct_index is None:
                correct_index = len(options)

            options.append(opt_clean)

        if (
            len(question_text) >= 3
            and MIN_OPTIONS_COUNT <= len(options) <= MAX_OPTIONS_COUNT
            and correct_index is not None
        ):
            questions.append(
                QuestionItem(
                    question=question_text[:MAX_QUESTION_LEN],
                    options=options,
                    correct_index=correct_index,
                )
            )

    return questions


def _parse_letter_options_format(cleaned_text: str) -> list[QuestionItem]:
    blocks = re.split(r"\n\s*\n+", cleaned_text)
    questions: list[QuestionItem] = []

    option_pattern = re.compile(r"^([#*\*✅✔✓])?\s*([A-Za-z])[\)\.]\s*(.+)$")
    question_prefix_pattern = re.compile(r"^\d+[\).]\s*")
    answer_key_pattern = re.compile(
        r"^(?:javob|to['’]?g['’]?ri\s*javob|answer|correct)\s*[:\-]\s*([A-Za-z])\b",
        re.IGNORECASE,
    )

    for block in blocks:
        lines = [line.strip() for line in block.splitlines() if line.strip()]
        if len(lines) < MIN_OPTIONS_COUNT + 1:
            continue

        question_text = question_prefix_pattern.sub("", lines[0]).strip()
        options: list[str] = []
        option_letters: list[str] = []
        correct_index: int | None = None
        key_letter: str | None = None

        for line in lines[1:]:
            key_match = answer_key_pattern.match(line)
            if key_match:
                key_letter = key_match.group(1).upper()
                continue

            opt_match = option_pattern.match(line)
            if not opt_match:
                if options:
                    extra_is_correct, extra_text = _strip_leading_marker(line)
                    if extra_text:
                        options[-1] = f"{options[-1]} {extra_text}"[:MAX_OPTION_LEN].strip()
                        if extra_is_correct and correct_index is None:
                            correct_index = len(options) - 1
                continue

            marker_char, letter, raw_opt_text = opt_match.groups()
            is_correct = bool(marker_char)
            opt_text = raw_opt_text.strip()[:MAX_OPTION_LEN]
            if not opt_text:
                continue

            if is_correct and correct_index is None:
                correct_index = len(options)

            option_letters.append(letter.upper())
            options.append(opt_text)

        if correct_index is None and key_letter and key_letter in option_letters:
            correct_index = option_letters.index(key_letter)

        if (
            len(question_text) >= 3
            and MIN_OPTIONS_COUNT <= len(options) <= MAX_OPTIONS_COUNT
            and correct_index is not None
        ):
            questions.append(
                QuestionItem(
                    question=question_text[:MAX_QUESTION_LEN],
                    options=options,
                    correct_index=correct_index,
                )
            )

    return questions


def parse_tests(raw_text: str) -> list[QuestionItem]:
    cleaned_text = _normalize_line_breaks(raw_text).strip()
    if not cleaned_text:
        return []

    plus_equals = _parse_plus_equals_format(cleaned_text)
    if plus_equals:
        return plus_equals

    return _parse_letter_options_format(cleaned_text)


def extract_text_from_file(file_bytes: bytes, filename: str) -> str:
    lower_name = filename.lower()

    if lower_name.endswith(".txt"):
        for encoding in ("utf-8", "utf-8-sig", "cp1251", "latin-1"):
            try:
                return file_bytes.decode(encoding)
            except UnicodeDecodeError:
                continue
        return file_bytes.decode("utf-8", errors="ignore")

    if lower_name.endswith(".docx"):
        doc = Document(io.BytesIO(file_bytes))
        parts: list[str] = []

        for paragraph in doc.paragraphs:
            text = paragraph.text.strip()
            if text:
                parts.append(text)

        for table in doc.tables:
            for row in table.rows:
                row_cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                if row_cells:
                    parts.append(" ".join(row_cells))

        return "\n\n".join(parts)

    if lower_name.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(file_bytes))
        pages: list[str] = []
        for page in reader.pages:
            page_text = page.extract_text() or ""
            if page_text.strip():
                pages.append(page_text.strip())
        return "\n\n".join(pages)

    raise ValueError(f"Qo'llab-quvvatlanmaydigan fayl formati: {filename}")


def format_sum(amount: int) -> str:
    return f"{amount:,}".replace(",", " ") + " so‘m"


def block_label(test_set: sqlite3.Row, block_num: int) -> str:
    total_q = int(test_set["total_questions"])
    if block_num == 0:
        return f"Barcha savollar ({total_q} ta)"
    start_q = (block_num - 1) * BLOCK_SIZE + 1
    end_q = min(block_num * BLOCK_SIZE, total_q)
    return f"{start_q}–{end_q}-savollar ({end_q - start_q + 1} ta)"


def build_blocks_keyboard(user_id: int, test_set: sqlite3.Row) -> InlineKeyboardMarkup:
    test_set_id = int(test_set["id"])
    blocks_count = int(test_set["blocks_count"])
    shuffle_on = db.get_shuffle(user_id)

    rows: list[list[InlineKeyboardButton]] = []

    for b in range(1, blocks_count + 1):
        unlocked = db.is_block_unlocked(user_id, test_set_id, b)
        status_icon = "✅" if unlocked else f"🔒 {format_sum(PRICE_PER_BLOCK)}"
        rows.append(
            [
                InlineKeyboardButton(
                    text=f"{block_label(test_set, b)} — {status_icon}",
                    callback_data=f"blk:{test_set_id}:{b}",
                )
            ]
        )

    unpaid_all = db.get_unpaid_blocks(user_id, test_set_id, 0)
    full_unlocked = len(unpaid_all) == 0
    full_icon = "✅" if full_unlocked else f"🔒 {format_sum(len(unpaid_all) * PRICE_PER_BLOCK)}"
    rows.append(
        [
            InlineKeyboardButton(
                text=f"📚 {block_label(test_set, 0)} — {full_icon}",
                callback_data=f"blk:{test_set_id}:0",
            )
        ]
    )

    shuffle_text = "🔀 Aralashtirish: YONIQ" if shuffle_on else "➡️ Aralashtirish: O‘CHIQ"
    rows.append(
        [
            InlineKeyboardButton(
                text=shuffle_text,
                callback_data=f"shf:{test_set_id}",
            )
        ]
    )

    return InlineKeyboardMarkup(inline_keyboard=rows)


async def show_test_set_menu(
    message: Message, user_id: int, test_set_id: int, edit: bool = False
) -> None:
    test_set = db.get_test_set(test_set_id)
    if not test_set:
        return

    total_q = int(test_set["total_questions"])
    blocks_count = int(test_set["blocks_count"])
    full_price = blocks_count * PRICE_PER_BLOCK
    shuffle_on = db.get_shuffle(user_id)

    text = (
        f"📘 <b>{test_set['title']}</b>\n"
        f"📊 Jami savollar: <b>{total_q} ta</b>\n"
        f"📦 50 talik bloklar soni: <b>{blocks_count} ta</b> (har biri {format_sum(PRICE_PER_BLOCK)})\n"
        f"💰 Barcha bloklar narxi: <b>{format_sum(full_price)}</b>\n"
        f"🔀 Aralashtirish: <b>{'Yoqilgan' if shuffle_on else 'O‘chirilgan'}</b>\n\n"
        "Ishlamoqchi bo‘lgan blokni yoki barcha savollarni tanlang:"
    )
    kb = build_blocks_keyboard(user_id, test_set)

    if edit:
        await message.edit_text(text, reply_markup=kb)
    else:
        await message.answer(text, reply_markup=kb)


def _format_quiz_question_header(current_idx: int, total: int, question_text: str) -> str:
    prefix = f"{current_idx + 1}/{total}. "
    allowed_len = max(1, MAX_QUESTION_LEN - len(prefix))
    return f"{prefix}{question_text[:allowed_len]}"


async def send_session_question(bot: Bot, session_id: int) -> None:
    session = db.get_session(session_id)
    if not session or session["status"] != "active":
        return

    chat_id = int(session["chat_id"])
    current_idx = int(session["current_idx"])
    score = int(session["score"])
    shuffle_enabled = bool(session["shuffle_enabled"])
    question_ids: list[int] = json.loads(session["question_ids_json"])
    total = len(question_ids)

    if current_idx >= total:
        percent = round((score / total) * 100) if total > 0 else 0
        db.finish_session(session_id)
        await bot.send_message(
            chat_id=chat_id,
            text=(
                "🏁 <b>Quiz yakunlandi!</b>\n\n"
                f"✅ To‘g‘ri javoblar: <b>{score} / {total}</b> ({percent}%)\n\n"
                "Yangi quiz boshlash uchun test fayl/matn yuboring yoki /mytests buyrug‘idan foydalaning."
            ),
        )
        return

    q_id = question_ids[current_idx]
    with db._connect() as conn:
        q_row = conn.execute("SELECT * FROM questions WHERE id = ?", (q_id,)).fetchone()

    if not q_row:
        db.advance_session(session_id, 0)
        await send_session_question(bot, session_id)
        return

    options: list[str] = json.loads(q_row["options_json"])
    correct_index = int(q_row["correct_index"])

    indexed_options = list(enumerate(options))
    if shuffle_enabled:
        random.shuffle(indexed_options)

    shuffled_options = [opt for _, opt in indexed_options]
    new_correct_index = next(
        i for i, (orig_idx, _) in enumerate(indexed_options) if orig_idx == correct_index
    )

    poll_msg = await bot.send_poll(
        chat_id=chat_id,
        question=_format_quiz_question_header(current_idx, total, q_row["question_text"]),
        options=shuffled_options,
        type="quiz",
        correct_option_id=new_correct_index,
        is_anonymous=False,
    )

    if poll_msg.poll:
        db.register_poll(
            poll_id=poll_msg.poll.id,
            session_id=session_id,
            question_idx=current_idx,
            correct_index=new_correct_index,
        )


async def launch_quiz(
    bot: Bot,
    chat_id: int,
    user_id: int,
    test_set_id: int,
    block_num: int,
    notify_message: Message | None = None,
) -> None:
    test_set = db.get_test_set(test_set_id)
    if not test_set:
        return

    rows = db.get_questions_for_scope(test_set_id, block_num)
    if not rows:
        if notify_message:
            await notify_message.answer("⚠️ Tanlangan blokda savollar topilmadi.")
        return

    question_ids = [int(r["id"]) for r in rows]
    shuffle_enabled = db.get_shuffle(user_id)
    if shuffle_enabled:
        random.shuffle(question_ids)

    session_id = db.create_quiz_session(
        chat_id=chat_id,
        user_id=user_id,
        test_set_id=test_set_id,
        block_num=block_num,
        question_ids=question_ids,
        shuffle_enabled=shuffle_enabled,
    )

    header_msg = (
        f"🚀 <b>{test_set['title']}</b>\n"
        f"📌 Rejim: <b>{block_label(test_set, block_num)}</b>\n"
        f"🔀 Aralashtirish: <b>{'Yoqilgan' if shuffle_enabled else 'O‘chirilgan'}</b>\n"
        "To‘xtatish uchun: /stop"
    )
    if notify_message:
        await notify_message.answer(header_msg)
    else:
        await bot.send_message(chat_id=chat_id, text=header_msg)

    await send_session_question(bot=bot, session_id=session_id)


@router.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext) -> None:
    await state.clear()
    if message.from_user:
        db.ensure_user(
            message.from_user.id, message.from_user.username, message.from_user.full_name
        )

    await message.answer(
        "👋 Salom! Menga test savollarini <b>matn</b> yoki <b>.txt, .docx, .pdf</b> fayl "
        "ko‘rinishida yuboring — men ularni 50 talik bloklarga bo‘lib, <b>Quiz</b> shaklida "
        "yechishga beraman.\n\n"
        "<b>Buyruqlar:</b>\n"
        "• /mytests — yuklangan testlarim\n"
        "• /groupquiz — guruhda testni ishga tushirish\n"
        "• /stop — joriy quizni to‘xtatish"
    )


@router.message(Command("stop"))
async def cmd_stop(message: Message, state: FSMContext) -> None:
    await state.clear()
    active = db.get_active_session_for_chat(message.chat.id)
    if not active:
        await message.answer("Hozir bu chatda faol quiz yo‘q.")
        return

    db.finish_session(int(active["id"]))
    await message.answer("🛑 Joriy quiz to‘xtatildi.")


@router.message(Command("mytests"))
async def cmd_mytests(message: Message) -> None:
    if not message.from_user:
        return
    db.ensure_user(
        message.from_user.id, message.from_user.username, message.from_user.full_name
    )

    sets = db.get_user_test_sets(message.from_user.id)
    if not sets:
        await message.answer("Sizda hali yuklangan test to‘plamlari yo‘q. Fayl yoki matn yuboring.")
        return

    buttons = [
        [
            InlineKeyboardButton(
                text=f"📘 {s['title']} ({s['total_questions']} ta)",
                callback_data=f"open_set:{s['id']}",
            )
        ]
        for s in sets
    ]
    await message.answer(
        "📂 <b>Sizning test to‘plamlaringiz:</b>",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@router.message(Command("groupquiz"))
async def cmd_groupquiz(message: Message) -> None:
    if message.chat.type == "private":
        await message.answer(
            "Bu buyruq guruhlarda ishlaydi. Botni guruhga qo‘shing va guruh ichida <code>/groupquiz</code> yozing."
        )
        return

    if not message.from_user:
        return

    sets = db.get_user_test_sets(message.from_user.id, limit=5)
    if not sets:
        await message.answer(
            "⚠️ Avval shaxsiy chatda botga test fayli/matn yuboring, so‘ng guruhda <code>/groupquiz</code> bosing."
        )
        return

    buttons = []
    for s in sets:
        if db.is_block_unlocked(message.from_user.id, int(s["id"]), 0) or any(
            db.is_block_unlocked(message.from_user.id, int(s["id"]), b)
            for b in range(1, int(s["blocks_count"]) + 1)
        ):
            buttons.append(
                [
                    InlineKeyboardButton(
                        text=f"▶️ {s['title']} ({s['total_questions']} ta)",
                        callback_data=f"grp_open:{s['id']}:{message.from_user.id}",
                    )
                ]
            )

    if not buttons:
        await message.answer(
            "⚠️ Sizda hali ochilgan (to‘lovi tasdiqlangan) test bloklari yo‘q. Avval shaxsiy chatda blokni faollashtiring."
        )
        return

    await message.answer(
        "👥 <b>Guruh uchun test to‘plamini tanlang:</b>",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@router.callback_query(F.data.startswith("open_set:"))
async def cb_open_set(callback: CallbackQuery) -> None:
    if not callback.from_user or not isinstance(callback.message, Message):
        return
    test_set_id = int(callback.data.split(":", 1)[1])
    await show_test_set_menu(
        message=callback.message,
        user_id=callback.from_user.id,
        test_set_id=test_set_id,
        edit=True,
    )
    await callback.answer()


@router.callback_query(F.data.startswith("shf:"))
async def cb_toggle_shuffle(callback: CallbackQuery) -> None:
    if not callback.from_user or not isinstance(callback.message, Message):
        return
    test_set_id = int(callback.data.split(":", 1)[1])
    db.toggle_shuffle(callback.from_user.id)
    await show_test_set_menu(
        message=callback.message,
        user_id=callback.from_user.id,
        test_set_id=test_set_id,
        edit=True,
    )
    await callback.answer("Aralashtirish holati o‘zgartirildi")


@router.callback_query(F.data.startswith("blk:"))
async def cb_select_block(callback: CallbackQuery) -> None:
    if not callback.from_user or not isinstance(callback.message, Message):
        return

    _, raw_set_id, raw_block = callback.data.split(":")
    test_set_id = int(raw_set_id)
    block_num = int(raw_block)
    user_id = callback.from_user.id

    test_set = db.get_test_set(test_set_id)
    if not test_set:
        await callback.answer("Test topilmadi", show_alert=True)
        return

    if db.is_block_unlocked(user_id, test_set_id, block_num):
        await callback.answer()
        await launch_quiz(
            bot=callback.bot,
            chat_id=callback.message.chat.id,
            user_id=user_id,
            test_set_id=test_set_id,
            block_num=block_num,
            notify_message=callback.message,
        )
        return

    unpaid = db.get_unpaid_blocks(user_id, test_set_id, block_num)
    amount = len(unpaid) * PRICE_PER_BLOCK

    pay_buttons: list[list[InlineKeyboardButton]] = []
    if PAYMENT_PROVIDER_TOKEN:
        pay_buttons.append(
            [
                InlineKeyboardButton(
                    text=f"💳 Onlayn to‘lov ({format_sum(amount)})",
                    callback_data=f"pay_online:{test_set_id}:{block_num}:{amount}",
                )
            ]
        )

    pay_buttons.append(
        [
            InlineKeyboardButton(
                text="📎 Karta orqali to‘lab, chek yuborish",
                callback_data=f"pay_card:{test_set_id}:{block_num}:{amount}",
            )
        ]
    )
    pay_buttons.append(
        [
            InlineKeyboardButton(
                text="⬅️ Orqaga",
                callback_data=f"open_set:{test_set_id}",
            )
        ]
    )

    online_note = (
        "• <b>Onlayn to‘lov:</b> to‘lov o‘tishi bilanoq avtomatik ochiladi.\n"
        if PAYMENT_PROVIDER_TOKEN
        else ""
    )

    await callback.message.edit_text(
        f"🔒 <b>{block_label(test_set, block_num)}</b> hali ochilmagan.\n\n"
        f"💰 To‘lov summasi: <b>{format_sum(amount)}</b> ({len(unpaid)} ta blok × {format_sum(PRICE_PER_BLOCK)})\n"
        f"🏦 Karta raqami: <code>{CARD_NUMBER}</code>\n"
        f"👤 Karta egasi: <b>{CARD_HOLDER}</b>\n\n"
        f"{online_note}"
        "• <b>Karta + chek:</b> kartaga o‘tkazib, chekni yuboring (admin tasdiqlagach ochiladi).",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=pay_buttons),
    )
    await callback.answer()


@router.callback_query(F.data.startswith("pay_online:"))
async def cb_pay_online(callback: CallbackQuery) -> None:
    if not callback.from_user or not isinstance(callback.message, Message):
        return

    if not PAYMENT_PROVIDER_TOKEN:
        await callback.answer(
            "Onlayn to‘lov provayderi hali ulanmagan. Karta orqali to‘lang.",
            show_alert=True,
        )
        return

    _, raw_set_id, raw_block, raw_amount = callback.data.split(":")
    test_set_id = int(raw_set_id)
    block_num = int(raw_block)
    amount = int(raw_amount)

    test_set = db.get_test_set(test_set_id)
    if not test_set:
        await callback.answer("Test topilmadi", show_alert=True)
        return

    label = block_label(test_set, block_num)
    payload = f"inv:{callback.from_user.id}:{test_set_id}:{block_num}:{amount}"

    # UZS (tiyin/minimal birliksiz) uchun Telegram Payments da amount * 100 yuboriladi
    prices = [LabeledPrice(label=f"{test_set['title']} — {label}", amount=amount * 100)]

    await callback.bot.send_invoice(
        chat_id=callback.message.chat.id,
        title=f"Quiz blok — {label}",
        description=f"{test_set['title']} ({label}) uchun to‘lov",
        payload=payload,
        provider_token=PAYMENT_PROVIDER_TOKEN,
        currency=PAYMENT_CURRENCY,
        prices=prices,
    )
    await callback.answer()


@router.pre_checkout_query()
async def handle_pre_checkout(pre_checkout_query: PreCheckoutQuery) -> None:
    payload = pre_checkout_query.invoice_payload or ""
    if payload.startswith("inv:"):
        await pre_checkout_query.answer(ok=True)
    else:
        await pre_checkout_query.answer(ok=False, error_message="Noto‘g‘ri to‘lov ma’lumoti.")


@router.message(F.successful_payment)
async def handle_successful_payment(message: Message) -> None:
    if not message.from_user or not message.successful_payment:
        return

    payload = message.successful_payment.invoice_payload or ""
    parts = payload.split(":")
    if len(parts) != 5 or parts[0] != "inv":
        return

    _, raw_uid, raw_set_id, raw_block, raw_amount = parts
    user_id = int(raw_uid)
    test_set_id = int(raw_set_id)
    block_num = int(raw_block)
    amount = int(raw_amount)

    db.unlock_blocks(user_id, test_set_id, block_num)
    db.create_payment_request(
        user_id=user_id,
        test_set_id=test_set_id,
        block_num=block_num,
        amount=amount,
        method="online",
        status="approved",
    )

    await message.answer(
        f"🎉 <b>Onlayn to‘lov ({format_sum(amount)}) muvaffaqiyatli o‘tdi!</b>\n"
        "Test bloki darhol ochildi. Endi uni boshlashingiz mumkin."
    )
    await show_test_set_menu(
        message=message, user_id=user_id, test_set_id=test_set_id, edit=False
    )


@router.callback_query(F.data.startswith("grp_open:"))
async def cb_group_open_set(callback: CallbackQuery) -> None:
    if not callback.from_user or not isinstance(callback.message, Message):
        return

    _, raw_set_id, raw_owner_id = callback.data.split(":")
    test_set_id = int(raw_set_id)
    owner_id = int(raw_owner_id)

    if callback.from_user.id != owner_id and (not ADMIN_ID or callback.from_user.id != ADMIN_ID):
        await callback.answer("Bu menyu faqat test egasi uchun", show_alert=True)
        return

    test_set = db.get_test_set(test_set_id)
    if not test_set:
        await callback.answer("Test topilmadi", show_alert=True)
        return

    blocks_count = int(test_set["blocks_count"])
    buttons: list[list[InlineKeyboardButton]] = []

    for b in range(1, blocks_count + 1):
        if db.is_block_unlocked(owner_id, test_set_id, b):
            buttons.append(
                [
                    InlineKeyboardButton(
                        text=f"▶️ {block_label(test_set, b)}",
                        callback_data=f"grp_run:{test_set_id}:{b}:{owner_id}",
                    )
                ]
            )

    if db.is_block_unlocked(owner_id, test_set_id, 0):
        buttons.append(
            [
                InlineKeyboardButton(
                    text=f"▶️ {block_label(test_set, 0)}",
                    callback_data=f"grp_run:{test_set_id}:0:{owner_id}",
                )
            ]
        )

    await callback.message.edit_text(
        f"👥 <b>{test_set['title']}</b> — guruhda ishga tushirish uchun blokni tanlang:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )
    await callback.answer()


@router.callback_query(F.data.startswith("grp_run:"))
async def cb_group_run(callback: CallbackQuery) -> None:
    if not callback.from_user or not isinstance(callback.message, Message):
        return

    _, raw_set_id, raw_block, raw_owner_id = callback.data.split(":")
    test_set_id = int(raw_set_id)
    block_num = int(raw_block)
    owner_id = int(raw_owner_id)

    if callback.from_user.id != owner_id and (not ADMIN_ID or callback.from_user.id != ADMIN_ID):
        await callback.answer("Faqat test egasi ishga tushira oladi", show_alert=True)
        return

    await callback.answer("Guruhda quiz boshlanmoqda...")
    await launch_quiz(
        bot=callback.bot,
        chat_id=callback.message.chat.id,
        user_id=owner_id,
        test_set_id=test_set_id,
        block_num=block_num,
        notify_message=callback.message,
    )


@router.callback_query(F.data.startswith("pay_card:"))
async def cb_pay_card(callback: CallbackQuery, state: FSMContext) -> None:
    if not callback.from_user or not isinstance(callback.message, Message):
        return

    _, raw_set_id, raw_block, raw_amount = callback.data.split(":")
    test_set_id = int(raw_set_id)
    block_num = int(raw_block)
    amount = int(raw_amount)

    req_id = db.create_payment_request(
        user_id=callback.from_user.id,
        test_set_id=test_set_id,
        block_num=block_num,
        amount=amount,
        method="card",
        status="pending",
    )

    await state.set_state(UploadStates.waiting_receipt)
    await state.update_data(pending_payment_id=req_id)

    await callback.message.answer(
        f"🧾 <b>To‘lov so‘rovi #{req_id}</b>\n"
        f"💳 Karta: <code>{CARD_NUMBER}</code> ({CARD_HOLDER})\n"
        f"💰 Summa: <b>{format_sum(amount)}</b>\n\n"
        "Endi to‘lov chekining <b>rasmini</b> yoki <b>faylini</b> shu yerga yuboring."
    )
    await callback.answer()


@router.message(UploadStates.waiting_receipt, F.photo | F.document)
async def handle_receipt_upload(message: Message, state: FSMContext) -> None:
    if not message.from_user:
        return

    data = await state.get_data()
    req_id = data.get("pending_payment_id")
    if not req_id:
        await state.clear()
        return

    req = db.get_payment_request(int(req_id))
    if not req:
        await state.clear()
        await message.answer("⚠️ To‘lov so‘rovi topilmadi.")
        return

    if message.photo:
        file_id = message.photo[-1].file_id
        receipt_type = "photo"
    elif message.document:
        file_id = message.document.file_id
        receipt_type = "document"
    else:
        await message.answer("⚠️ Iltimos, chek rasmini yoki faylini yuboring.")
        return

    db.attach_receipt(int(req_id), file_id=file_id, receipt_type=receipt_type)
    await state.clear()

    test_set = db.get_test_set(int(req["test_set_id"]))
    set_title = test_set["title"] if test_set else f"ID #{req['test_set_id']}"
    blk_text = block_label(test_set, int(req["block_num"])) if test_set else f"Blok {req['block_num']}"

    await message.answer(
        f"✅ <b>Chek #{req_id} qabul qilindi!</b>\n"
        "Admin tekshirib tasdiqlashi bilan test bloki avtomatik ochiladi."
    )

    if ADMIN_ID:
        admin_kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(
                        text="✅ Tasdiqlash",
                        callback_data=f"adm_ok:{req_id}",
                    ),
                    InlineKeyboardButton(
                        text="❌ Rad etish",
                        callback_data=f"adm_no:{req_id}",
                    ),
                ]
            ]
        )
        caption = (
            f"🔔 <b>Yangi to‘lov cheki #{req_id}</b>\n"
            f"👤 Foydalanuvchi: <code>{message.from_user.id}</code> (@{message.from_user.username or 'yo‘q'})\n"
            f"📘 Test: <b>{set_title}</b>\n"
            f"📦 Blok: <b>{blk_text}</b>\n"
            f"💰 Summa: <b>{format_sum(int(req['amount']))}</b>"
        )
        if receipt_type == "photo":
            await message.bot.send_photo(
                chat_id=ADMIN_ID, photo=file_id, caption=caption, reply_markup=admin_kb
            )
        else:
            await message.bot.send_document(
                chat_id=ADMIN_ID, document=file_id, caption=caption, reply_markup=admin_kb
            )


@router.callback_query(F.data.startswith(("adm_ok:", "adm_no:")))
async def cb_admin_decision(callback: CallbackQuery) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID:
        await callback.answer("Faqat admin tasdiqlay oladi", show_alert=True)
        return

    action, raw_req_id = callback.data.split(":")
    req_id = int(raw_req_id)
    req = db.get_payment_request(req_id)
    if not req:
        await callback.answer("So‘rov topilmadi", show_alert=True)
        return

    if req["status"] != "pending":
        await callback.answer(f"Bu so‘rov allaqachon ko‘rib chiqilgan ({req['status']})", show_alert=True)
        return

    target_user_id = int(req["user_id"])
    test_set_id = int(req["test_set_id"])
    block_num = int(req["block_num"])

    if action == "adm_ok":
        db.set_payment_status(req_id, "approved")
        db.unlock_blocks(target_user_id, test_set_id, block_num)
        if isinstance(callback.message, Message):
            await callback.message.edit_reply_markup(reply_markup=None)
            await callback.message.reply(f"✅ Chek #{req_id} tasdiqlandi, blok ochildi.")
        await callback.bot.send_message(
            chat_id=target_user_id,
            text=(
                f"🎉 <b>To‘lovingiz (#{req_id}) tasdiqlandi!</b>\n"
                "Endi /mytests orqali testni boshlashingiz yoki /groupquiz orqali guruhda ishlashingiz mumkin."
            ),
        )
    else:
        db.set_payment_status(req_id, "rejected")
        if isinstance(callback.message, Message):
            await callback.message.edit_reply_markup(reply_markup=None)
            await callback.message.reply(f"❌ Chek #{req_id} rad etildi.")
        await callback.bot.send_message(
            chat_id=target_user_id,
            text=f"❌ <b>To‘lov cheki (#{req_id}) rad etildi.</b> Ma’lumotlarni tekshirib qayta yuboring.",
        )

    await callback.answer()


@router.message(StateFilter(None), F.document)
async def handle_test_document(message: Message) -> None:
    if not message.from_user or not message.document:
        return
    if message.chat.type != "private":
        return

    db.ensure_user(
        message.from_user.id, message.from_user.username, message.from_user.full_name
    )

    filename = message.document.file_name or "test_fayl"
    if not filename.lower().endswith(SUPPORTED_EXTENSIONS):
        await message.answer(
            "⚠️ Faqat <b>.txt</b>, <b>.docx</b> va <b>.pdf</b> fayllarni qabul qila olaman."
        )
        return

    try:
        file_info = await message.bot.get_file(message.document.file_id)
        if not file_info.file_path:
            raise ValueError("Fayl yo'li topilmadi")

        buffer = io.BytesIO()
        await message.bot.download_file(file_info.file_path, destination=buffer)
        raw_text = extract_text_from_file(buffer.getvalue(), filename)
    except Exception as exc:
        logger.exception("Fayl o'qishda xatolik (%s): %s", filename, exc)
        await message.answer(
            "⚠️ Fayl ichidagi matnni o‘qib bo‘lmadi. Fayl buzilmaganini yoki skanerlangan rasm emasligini tekshiring."
        )
        return

    parsed = parse_tests(raw_text)
    if not parsed:
        await message.answer(
            "⚠️ Fayl ichidan test savollarini ajratib bo‘lmadi. Formatni tekshiring."
        )
        return

    test_set_id = db.create_test_set(
        owner_id=message.from_user.id,
        title=filename,
        parsed_questions=parsed,
    )
    await show_test_set_menu(
        message=message,
        user_id=message.from_user.id,
        test_set_id=test_set_id,
        edit=False,
    )


@router.message(StateFilter(None), F.text)
async def handle_test_text(message: Message) -> None:
    if not message.from_user or not message.text:
        return
    if message.chat.type != "private":
        return

    text = message.text.strip()
    if not text or text.startswith("/"):
        return

    db.ensure_user(
        message.from_user.id, message.from_user.username, message.from_user.full_name
    )

    parsed = parse_tests(text)
    if not parsed:
        await message.answer(
            "⚠️ Testlarni aniqlab bo‘lmadi. To‘g‘ri javob oldida <code>#</code> yoki <code>*</code> belgisi borligini tekshiring."
        )
        return

    test_set_id = db.create_test_set(
        owner_id=message.from_user.id,
        title=f"Matnli test ({len(parsed)} savol)",
        parsed_questions=parsed,
    )
    await show_test_set_menu(
        message=message,
        user_id=message.from_user.id,
        test_set_id=test_set_id,
        edit=False,
    )


@router.poll_answer()
async def handle_poll_answer(poll_answer: PollAnswer) -> None:
    poll_info = db.get_poll_info(poll_answer.poll_id)
    if not poll_info:
        return

    session_id = int(poll_info["session_id"])
    correct_index = int(poll_info["correct_index"])

    session = db.get_session(session_id)
    if not session or session["status"] != "active":
        return

    chosen = poll_answer.option_ids or []
    earned = 1 if (chosen and chosen[0] == correct_index) else 0
    db.advance_session(session_id=session_id, add_score=earned)

    await send_session_question(bot=poll_answer.bot, session_id=session_id)


async def main() -> None:
    token = os.getenv("BOT_TOKEN", "").strip()
    if not token:
        raise RuntimeError("BOT_TOKEN topilmadi. .env faylni tekshiring.")

    bot = Bot(
        token=token,
        default=DefaultBotProperties(parse_mode=ParseMode.HTML),
    )
    dp = Dispatcher()
    dp.include_router(router)

    logger.info("Bot ishga tushdi...")
    await dp.start_polling(bot)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except (KeyboardInterrupt, SystemExit):
        logger.info("Bot to'xtatildi.")