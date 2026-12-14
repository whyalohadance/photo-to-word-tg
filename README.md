# Telegram Photo to Word (.docx) Bot

A lightweight Python Telegram bot that collects images—whether sent directly, uploaded as uncompressed files, or forwarded in bulk from other chats—and compiles them into a single, print-ready Microsoft Word (`.docx`) document.

## Features

- **Bulk & Forwarded Media Support:** Instantly queues large batches of forwarded photos or albums without blocking or dropping files.
- **Smart Debounced Notifications:** Groups incoming batches using a short timer so the bot sends a single confirmation instead of spamming after every photo.
- **Strict Order Preservation:** Sorts queued images by `message_id` before building the document so pages match the exact order in chat.
- **Auto-Formatting & EXIF Fix:** Automatically corrects image orientation (EXIF), handles CMYK/RGBA conversion, and scales tall screenshots to fit cleanly within page bounds.
- **Zero Disk Clutter:** Downloads, processes, and compiles everything in memory using `io.BytesIO`.

## Bot Commands

| Command | Description |
| :--- | :--- |
| `/start` | Initialize the bot and reset the current image queue |
| `/done` | Download queued images, build the `.docx` file, and send it back |
| `/clear` | Clear all currently queued images |

## Requirements

- Python 3.9+
- A Telegram Bot Token from [@BotFather](https://t.me/BotFather)

## Installation

1. Clone the repository:
   ```bash
   git clone [https://github.com/your-username/your-repo-name.git](https://github.com/your-username/your-repo-name.git)
   cd your-repo-name
   ```

2. Install dependencies:
   ```bash
   pip install pyTelegramBotAPI python-docx Pillow
   ```

3. Set your bot token as an environment variable and run the script:
   ```bash
   export TELEGRAM_BOT_TOKEN="your_bot_token_here"
   python3 photo_to_word_bot.py
   ```

## Usage

1. Start the bot in Telegram with `/start`.
2. Send or forward as many photos, albums, or uncompressed image files as needed.
3. Wait for the batch confirmation, then send `/done`.
4. Receive your compiled `Photos_N.docx` file directly in the chat.
