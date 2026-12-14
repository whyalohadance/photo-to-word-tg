import io
import os
import threading
import telebot
from dotenv import load_dotenv
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image, ImageOps

load_dotenv()
TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN")
if not TELEGRAM_BOT_TOKEN:
    raise ValueError("TELEGRAM_BOT_TOKEN is missing. Add it to .env or your environment variables.")

bot = telebot.TeleBot(TELEGRAM_BOT_TOKEN, num_threads=8)

lock = threading.Lock()
user_photos = {}   # chat_id -> list[(message_id, file_id)]
batch_counts = {}  # chat_id -> сколько фото пришло в текущей пачке
batch_timers = {}  # chat_id -> активный таймер ожидания окончания пачки

BATCH_DELAY_SEC = 1.5
IMAGE_EXTENSIONS = (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tiff")


def cancel_timer_unlocked(chat_id):
    timer = batch_timers.pop(chat_id, None)
    if timer:
        timer.cancel()


def notify_batch_received(chat_id):
    with lock:
        added = batch_counts.pop(chat_id, 0)
        batch_timers.pop(chat_id, None)
        total = len(user_photos.get(chat_id, []))

    if added > 0:
        bot.send_message(
            chat_id,
            f"✅ Принято пачкой: +{added} фото (всего в очереди: {total} шт.).\n"
            "Можешь переслать ещё или написать /done для сборки Word."
        )


@bot.message_handler(commands=['start', 'clear'])
def start_or_clear(message):
    chat_id = message.chat.id
    with lock:
        cancel_timer_unlocked(chat_id)
        user_photos[chat_id] = []
        batch_counts[chat_id] = 0

    bot.reply_to(
        message,
        "📥 Готов принимать фото!\n"
        "1. Пересылай сразу сколько угодно картинок/альбомов из любых чатов.\n"
        "2. Когда закончишь, напиши /done — соберу всё в Word (.docx) в правильном порядке.\n"
        "Очистить очередь: /clear"
    )


@bot.message_handler(content_types=['photo', 'document'])
def handle_photos(message):
    chat_id = message.chat.id
    file_id = None

    if message.content_type == 'photo':
        file_id = message.photo[-1].file_id
    elif message.content_type == 'document':
        mime = message.document.mime_type or ""
        fname = (message.document.file_name or "").lower()
        if mime.startswith('image/') or fname.endswith(IMAGE_EXTENSIONS):
            file_id = message.document.file_id

    if not file_id:
        return

    with lock:
        user_photos.setdefault(chat_id, []).append((message.message_id, file_id))
        batch_counts[chat_id] = batch_counts.get(chat_id, 0) + 1

        cancel_timer_unlocked(chat_id)
        timer = threading.Timer(BATCH_DELAY_SEC, notify_batch_received, args=[chat_id])
        timer.daemon = True
        batch_timers[chat_id] = timer
        timer.start()


@bot.message_handler(commands=['done'])
def build_docx(message):
    chat_id = message.chat.id

    with lock:
        cancel_timer_unlocked(chat_id)
        batch_counts.pop(chat_id, None)
        items = user_photos.pop(chat_id, [])

    if not items:
        bot.reply_to(message, "Сначала перешли хотя бы одно фото!")
        return

    items.sort(key=lambda x: x[0])

    bot.send_message(chat_id, f"⏳ Скачиваю и собираю Word из {len(items)} фото...")

    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.6)
        section.right_margin = Inches(0.6)

    max_w_in = 6.5
    max_h_in = 9.5
    added_count = 0
    failed_count = 0

    for _, file_id in items:
        try:
            file_info = bot.get_file(file_id)
            img_bytes = bot.download_file(file_info.file_path)

            img = Image.open(io.BytesIO(img_bytes))
            img = ImageOps.exif_transpose(img)
            if img.mode not in ("RGB", "RGBA"):
                img = img.convert("RGB")

            clean_stream = io.BytesIO()
            img.save(clean_stream, format="PNG")
            clean_stream.seek(0)

            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run()

            w_px, h_px = img.size
            aspect = w_px / h_px
            if max_w_in / aspect <= max_h_in:
                run.add_picture(clean_stream, width=Inches(max_w_in))
            else:
                run.add_picture(clean_stream, height=Inches(max_h_in))

            added_count += 1
        except Exception as e:
            failed_count += 1
            print(f"Ошибка обработки файла {file_id}: {e}")

    if added_count == 0:
        bot.send_message(chat_id, "❌ Не удалось обработать ни одно изображение.")
        return

    try:
        docx_stream = io.BytesIO()
        doc.save(docx_stream)
        docx_stream.seek(0)

        caption = f"📄 Готово! Вставлено изображений: {added_count} шт."
        if failed_count:
            caption += f" (пропущено из-за ошибок: {failed_count})"

        bot.send_document(
            chat_id,
            docx_stream,
            visible_file_name=f"Photos_{added_count}.docx",
            caption=caption
        )
    except Exception as e:
        bot.reply_to(message, f"Ошибка при отправке Word: {e}")


if __name__ == "__main__":
    print("Бот запущен! Пересылай фотографии пачками и пиши /done")
    bot.infinity_polling(skip_pending=True)