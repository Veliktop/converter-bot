import asyncio
import logging
import os
import shutil
import subprocess
import tempfile
import uuid
import zipfile
from pathlib import Path

from aiogram import Bot, Dispatcher, F
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.filters import CommandStart
from aiogram.types import (
    CallbackQuery,
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)
import pandas as pd
from pdf2docx import Converter
from PIL import Image, ImageOps

BOT_TOKEN = os.getenv("BOT_TOKEN", "")
MAX_FILE_SIZE_MB = 20

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("converter")

bot = Bot(token=BOT_TOKEN, default=DefaultBotProperties(parse_mode=ParseMode.HTML))
dp = Dispatcher()

PENDING_FILES: dict[str, dict] = {}

start_kb = ReplyKeyboardMarkup(
    keyboard=[[KeyboardButton(text="Старт")]],
    resize_keyboard=True,
)

DOC_EXTS = {".doc", ".docx", ".odt", ".rtf", ".txt"}
SHEET_EXTS = {".xls", ".xlsx", ".ods", ".csv"}
SLIDE_EXTS = {".ppt", ".pptx", ".odp"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tiff", ".gif"}
VIDEO_EXTS = {".mp4", ".mov", ".avi", ".mkv", ".webm"}
AUDIO_EXTS = {".mp3", ".wav", ".ogg", ".opus", ".flac", ".m4a", ".aac"}


def human_size(num_bytes: int) -> str:
    for unit in ("Б", "КБ", "МБ", "ГБ"):
        if num_bytes < 1024:
            return f"{num_bytes:.1f} {unit}" if unit != "Б" else f"{num_bytes} {unit}"
        num_bytes /= 1024
    return f"{num_bytes:.1f} ТБ"


def norm_ext(ext: str) -> str:
    ext = ext.lower()
    return ".jpg" if ext == ".jpeg" else ext


def get_targets_for_ext(ext: str, is_video_note: bool = False) -> list[tuple[str, str]]:
    ext = norm_ext(ext)

    if ext in DOC_EXTS:
        options = [
            ("docx", "DOCX"),
            ("odt", "ODT"),
            ("rtf", "RTF"),
            ("txt", "TXT"),
            ("html", "HTML"),
            ("pdf", "PDF"),
        ]
        return [o for o in options if f".{o[0]}" != ext]

    if ext == ".pdf":
        return [
            ("docx", "DOCX"),
            ("txt", "TXT"),
            ("html", "HTML"),
            ("png", "Страницы PNG"),
            ("jpg", "Страницы JPG"),
        ]

    if ext in SHEET_EXTS:
        options = [
            ("xlsx", "XLSX"),
            ("csv", "CSV"),
            ("ods", "ODS"),
            ("html", "HTML"),
            ("pdf", "PDF"),
        ]
        return [o for o in options if f".{o[0]}" != ext]

    if ext in SLIDE_EXTS:
        options = [
            ("pptx", "PPTX"),
            ("odp", "ODP"),
            ("pdf", "PDF"),
        ]
        return [o for o in options if f".{o[0]}" != ext]

    if ext in IMAGE_EXTS:
        options = [
            ("png", "PNG"),
            ("jpg", "JPG"),
            ("webp", "WEBP"),
            ("bmp", "BMP"),
            ("tiff", "TIFF"),
            ("pdf", "PDF"),
            ("compress_img", "Сжать"),
            ("mirror_img", "Зеркало"),
            ("shakal_img", "Шакал"),
        ]
        return [o for o in options if f".{o[0]}" != ext]

    if ext in VIDEO_EXTS or is_video_note:
        options = [
            ("mp4", "MP4"),
            ("mkv", "MKV"),
            ("webm", "WEBM"),
            ("avi", "AVI"),
            ("mov", "MOV"),
            ("gif", "GIF"),
            ("circle", "Кружок"),
            ("mp3", "Звук MP3"),
            ("wav", "Звук WAV"),
            ("m4a", "Звук M4A"),
        ]
        return [o for o in options if f".{o[0]}" != ext]

    if ext in AUDIO_EXTS:
        options = [
            ("mp3", "MP3"),
            ("wav", "WAV"),
            ("ogg", "OGG"),
            ("m4a", "M4A"),
            ("flac", "FLAC"),
            ("speed_15", "Ускорить 1.5x"),
        ]
        current = ".ogg" if ext == ".opus" else ext
        return [o for o in options if f".{o[0]}" != current]

    return []


def build_keyboard(token: str, targets: list[tuple[str, str]]) -> InlineKeyboardMarkup:
    rows = []
    row = []
    for action, label in targets:
        row.append(InlineKeyboardButton(text=label, callback_data=f"conv:{token}:{action}"))
        if len(row) == 3:
            rows.append(row)
            row = []
    if row:
        rows.append(row)
    rows.append([InlineKeyboardButton(text="Отмена", callback_data=f"cancel:{token}")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def convert_libreoffice(src: Path, out_dir: Path, target_ext: str) -> Path:
    cmd = [
        "libreoffice",
        "--headless",
        "--nologo",
        "--nofirststartwizard",
        "--convert-to",
        target_ext,
        "--outdir",
        str(out_dir),
        str(src),
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=150)
    if res.returncode != 0:
        raise RuntimeError(f"LibreOffice: {(res.stderr or res.stdout)[-250:]}")
    out_file = out_dir / f"{src.stem}.{target_ext}"
    if not out_file.exists():
        raise RuntimeError("Выходной файл не создан")
    return out_file


def convert_pdf_to_docx(src: Path, out_dir: Path) -> Path:
    out_file = out_dir / f"{src.stem}.docx"
    cv = Converter(str(src))
    try:
        cv.convert(str(out_file))
    finally:
        cv.close()
    return out_file


def convert_pdf_to_images(src: Path, out_dir: Path, fmt: str) -> Path:
    pages_dir = out_dir / "pages"
    pages_dir.mkdir(exist_ok=True)
    flag = "-png" if fmt == "png" else "-jpeg"
    cmd = ["pdftoppm", flag, "-r", "150", str(src), str(pages_dir / "page")]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=150)
    if res.returncode != 0:
        raise RuntimeError(f"pdftoppm: {res.stderr[-250:]}")

    files = sorted(pages_dir.iterdir())
    if not files:
        raise RuntimeError("Не удалось извлечь страницы из PDF")

    if len(files) == 1:
        single_out = out_dir / f"{src.stem}.{fmt}"
        shutil.move(str(files[0]), str(single_out))
        return single_out

    zip_out = out_dir / f"{src.stem}_{fmt}_pages.zip"
    with zipfile.ZipFile(zip_out, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in files:
            zf.write(f, arcname=f.name)
    return zip_out


def convert_sheet(src: Path, out_dir: Path, action: str) -> Path:
    ext = norm_ext(src.suffix)
    out_file = out_dir / f"{src.stem}.{action}"

    if ext == ".csv":
        df = pd.read_csv(src)
    elif ext in {".xls", ".xlsx"}:
        df = pd.read_excel(src)
    elif ext == ".ods":
        df = pd.read_excel(src, engine="odf")
    else:
        return convert_libreoffice(src, out_dir, action)

    if action == "csv":
        df.to_csv(out_file, index=False)
        return out_file
    if action == "xlsx":
        df.to_excel(out_file, index=False)
        return out_file
    if action == "html":
        df.to_html(out_file, index=False)
        return out_file
    return convert_libreoffice(src, out_dir, action)


def convert_image(src: Path, out_dir: Path, action: str) -> Path:
    with Image.open(src) as img:
        if action == "compress_img":
            out_file = out_dir / f"{src.stem}_compressed.jpg"
            rgb = img.convert("RGB")
            rgb.save(out_file, format="JPEG", quality=70, optimize=True)
            return out_file

        if action == "mirror_img":
            out_file = out_dir / f"{src.stem}_mirror.png"
            mirrored = ImageOps.mirror(img)
            mirrored.save(out_file, format="PNG")
            return out_file

        if action == "shakal_img":
            out_file = out_dir / f"{src.stem}_shakal.jpg"
            rgb = img.convert("RGB")
            w, h = rgb.size
            small = rgb.resize((max(48, w // 6), max(48, h // 6)), Image.Resampling.NEAREST)
            back = small.resize((w, h), Image.Resampling.NEAREST)
            back.save(out_file, format="JPEG", quality=12, optimize=True)
            return out_file

        if action == "pdf":
            out_file = out_dir / f"{src.stem}.pdf"
            rgb = img.convert("RGB")
            rgb.save(out_file, format="PDF", resolution=150.0)
            return out_file

        fmt_map = {
            "jpg": "JPEG",
            "png": "PNG",
            "webp": "WEBP",
            "bmp": "BMP",
            "tiff": "TIFF",
        }
        out_file = out_dir / f"{src.stem}.{action}"
        if action in {"jpg", "bmp"}:
            img = img.convert("RGB")
        kwargs = {"quality": 90} if action in {"jpg", "webp"} else {}
        img.save(out_file, format=fmt_map[action], **kwargs)
        return out_file


def convert_media(src: Path, out_dir: Path, action: str) -> Path:
    if action == "circle":
        out_file = out_dir / f"{src.stem}_circle.mp4"
        cmd = [
            "ffmpeg", "-y", "-i", str(src),
            "-vf", "crop='min(iw,ih)':'min(iw,ih)',scale=512:512,fps=30",
            "-c:v", "libx264", "-crf", "25", "-preset", "fast",
            "-c:a", "aac", "-b:a", "128k",
            "-t", "60",
            str(out_file),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=240)
        if res.returncode != 0 or not out_file.exists():
            raise RuntimeError(f"FFmpeg: {res.stderr[-250:]}")
        return out_file

    if action == "speed_15":
        out_file = out_dir / f"{src.stem}_1.5x{src.suffix or '.mp3'}"
        cmd = [
            "ffmpeg", "-y", "-i", str(src),
            "-filter:a", "atempo=1.5",
            str(out_file),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=240)
        if res.returncode != 0 or not out_file.exists():
            raise RuntimeError(f"FFmpeg: {res.stderr[-250:]}")
        return out_file

    out_file = out_dir / f"{src.stem}.{action}"
    cmd_map = {
        "mp3": ["ffmpeg", "-y", "-i", str(src), "-vn", "-ab", "192k", str(out_file)],
        "wav": ["ffmpeg", "-y", "-i", str(src), "-vn", str(out_file)],
        "ogg": ["ffmpeg", "-y", "-i", str(src), "-vn", "-c:a", "libopus", "-b:a", "128k", str(out_file)],
        "m4a": ["ffmpeg", "-y", "-i", str(src), "-vn", "-c:a", "aac", "-b:a", "192k", str(out_file)],
        "flac": ["ffmpeg", "-y", "-i", str(src), "-vn", "-c:a", "flac", str(out_file)],
        "mp4": [
            "ffmpeg", "-y", "-i", str(src),
            "-c:v", "libx264", "-crf", "24", "-preset", "fast",
            "-c:a", "aac", "-b:a", "128k",
            str(out_file),
        ],
        "mkv": [
            "ffmpeg", "-y", "-i", str(src),
            "-c:v", "libx264", "-crf", "24", "-preset", "fast",
            "-c:a", "aac", "-b:a", "128k",
            str(out_file),
        ],
        "webm": [
            "ffmpeg", "-y", "-i", str(src),
            "-c:v", "libvpx-vp9", "-crf", "30", "-b:v", "0",
            "-c:a", "libopus",
            str(out_file),
        ],
        "avi": [
            "ffmpeg", "-y", "-i", str(src),
            "-c:v", "mpeg4", "-q:v", "5",
            "-c:a", "mp3", "-b:a", "128k",
            str(out_file),
        ],
        "mov": [
            "ffmpeg", "-y", "-i", str(src),
            "-c:v", "libx264", "-crf", "23", "-preset", "fast",
            "-c:a", "aac", "-b:a", "128k",
            str(out_file),
        ],
        "gif": [
            "ffmpeg", "-y", "-i", str(src),
            "-vf", "fps=12,scale=480:-1:flags=lanczos",
            str(out_file),
        ],
    }
    cmd = cmd_map.get(action)
    if not cmd:
        raise ValueError(f"Неподдерживаемый формат: {action}")

    res = subprocess.run(cmd, capture_output=True, text=True, timeout=240)
    if res.returncode != 0 or not out_file.exists():
        raise RuntimeError(f"FFmpeg: {res.stderr[-250:]}")
    return out_file


def run_conversion(src: Path, out_dir: Path, action: str) -> Path:
    ext = norm_ext(src.suffix)

    if ext == ".pdf":
        if action == "docx":
            return convert_pdf_to_docx(src, out_dir)
        if action in {"png", "jpg"}:
            return convert_pdf_to_images(src, out_dir, action)
        return convert_libreoffice(src, out_dir, action)

    if ext in SHEET_EXTS:
        return convert_sheet(src, out_dir, action)

    if ext in DOC_EXTS or ext in SLIDE_EXTS:
        return convert_libreoffice(src, out_dir, action)

    if ext in IMAGE_EXTS:
        return convert_image(src, out_dir, action)

    if ext in VIDEO_EXTS or ext in AUDIO_EXTS or action in {"circle", "speed_15"}:
        return convert_media(src, out_dir, action)

    raise ValueError("Неподдерживаемый формат файла")


@dp.message(CommandStart())
@dp.message(F.text == "Старт")
async def cmd_start(message: Message):
    text = (
        "<b>Универсальный конвертер</b>\n"
        "<i>Кидай файл и выбирай формат</i>"
    )
    await message.answer(text, reply_markup=start_kb)


@dp.message(F.document | F.photo | F.video | F.video_note | F.audio | F.voice)
async def handle_file(message: Message):
    file_id = None
    file_name = None
    file_size = 0
    is_video_note = False

    if message.document:
        file_id = message.document.file_id
        file_name = message.document.file_name or "document"
        file_size = message.document.file_size or 0
    elif message.photo:
        photo = message.photo[-1]
        file_id = photo.file_id
        file_name = f"photo_{photo.file_unique_id}.jpg"
        file_size = photo.file_size or 0
    elif message.video:
        file_id = message.video.file_id
        file_name = message.video.file_name or f"video_{message.video.file_unique_id}.mp4"
        file_size = message.video.file_size or 0
    elif message.video_note:
        file_id = message.video_note.file_id
        file_name = f"note_{message.video_note.file_unique_id}.mp4"
        file_size = message.video_note.file_size or 0
        is_video_note = True
    elif message.audio:
        file_id = message.audio.file_id
        file_name = message.audio.file_name or f"audio_{message.audio.file_unique_id}.mp3"
        file_size = message.audio.file_size or 0
    elif message.voice:
        file_id = message.voice.file_id
        file_name = f"voice_{message.voice.file_unique_id}.ogg"
        file_size = message.voice.file_size or 0

    if file_size > MAX_FILE_SIZE_MB * 1024 * 1024:
        await message.answer(
            "<b>Файл не обработан</b>\n"
            "<i>Попробуй отправить файл меньшего размера</i>",
            reply_markup=start_kb,
        )
        return

    ext = Path(file_name).suffix.lower()
    targets = get_targets_for_ext(ext, is_video_note=is_video_note)
    if not targets:
        await message.answer(
            f"<b>Формат не поддерживается</b>\n"
            f"<i>{ext or 'без расширения'}</i>",
            reply_markup=start_kb,
        )
        return

    token = uuid.uuid4().hex[:10]
    PENDING_FILES[token] = {
        "file_id": file_id,
        "file_name": file_name,
        "file_size": file_size,
    }

    card = (
        f"<b>{file_name}</b>\n"
        f"<i>{human_size(file_size)} · выбери формат:</i>"
    )
    await message.answer(card, reply_markup=build_keyboard(token, targets))


@dp.callback_query(F.data.startswith("cancel:"))
async def handle_cancel(callback: CallbackQuery):
    token = callback.data.split(":", 1)[1]
    PENDING_FILES.pop(token, None)
    await callback.message.edit_text("<i>Действие отменено</i>")
    await callback.answer()


@dp.callback_query(F.data.startswith("conv:"))
async def handle_convert(callback: CallbackQuery):
    _, token, action = callback.data.split(":", 2)
    info = PENDING_FILES.pop(token, None)
    if not info:
        await callback.answer("Отправь файл заново", show_alert=True)
        return

    await callback.answer()
    await callback.message.edit_text(
        f"<b>{info['file_name']}</b> → <b>{action.upper()}</b>\n"
        "<i>Конвертирую...</i>"
    )

    tmp_dir = Path(tempfile.mkdtemp(prefix="conv_"))
    try:
        src_path = tmp_dir / info["file_name"]
        tg_file = await bot.get_file(info["file_id"])
        await bot.download_file(tg_file.file_path, destination=src_path)

        out_path = await asyncio.to_thread(run_conversion, src_path, tmp_dir, action)
        out_size = out_path.stat().st_size
        if out_size > 50 * 1024 * 1024:
            raise RuntimeError("Итоговый файл получился слишком большим для отправки")

        caption = f"<b>{out_path.name}</b>\n<i>{human_size(out_size)}</i>"
        if action == "circle":
            await callback.message.answer_video_note(FSInputFile(out_path))
        else:
            await callback.message.answer_document(FSInputFile(out_path), caption=caption)
        await callback.message.delete()

    except Exception as e:
        log.exception("Ошибка конвертации")
        await callback.message.edit_text(
            f"<b>Ошибка конвертации</b>\n"
            f"<i>{str(e)[:200]}</i>"
        )
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


async def main():
    if not BOT_TOKEN:
        raise SystemExit("Не задан BOT_TOKEN!")
    log.info("Бот-конвертер запущен")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
