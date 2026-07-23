import os
import subprocess
import shutil
import img2pdf
from telegram import Update, ReplyKeyboardMarkup, ReplyKeyboardRemove
from telegram.ext import (
    ApplicationBuilder,
    CommandHandler,
    MessageHandler,
    filters,
    ContextTypes
)

TOKEN = '8704916728:AAH51eDRcT4aPc39BmlfbGEXMD4MnTdmzjQ'

# In-memory storage for user photo sessions: { user_id: [list_of_image_paths] }
USER_SESSIONS = {}

# Keyboard layouts
MAIN_KEYBOARD = ReplyKeyboardMarkup([['/start', '/help']], resize_keyboard=True)
CONVERT_KEYBOARD = ReplyKeyboardMarkup(
    [['📄 Convert to PDF', '❌ Clear Images']], 
    resize_keyboard=True
)

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    clear_user_session(user_id)
    await update.message.reply_text(
        "ស្វាគមន៍មកកាន់ Telegram Bot!\n\n"
        "• ផ្ញើររូបភាព (អាចផ្ញើច្រើនរូបរួចចុច '📄 Convert to PDF')\n"
        "• ឬ ផ្ញើឯកសារ .docx / .xlsx ដើម្បីបំប្លែងទៅជា PDF",
        reply_markup=MAIN_KEYBOARD
    )

async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "របៀបប្រើប្រាស់:\n"
        "1. ផ្ញើររូបភាពមួយ ឬច្រើនរូប\n"
        "2. ចុច '📄 Convert to PDF' ដើម្បីរួមបញ្ចូលជារូបតែមួយ\n"
        "3. ឬ ផ្ញើឯកសារ Word (.docx) / Excel (.xlsx) ភ្លាមៗ!",
        reply_markup=MAIN_KEYBOARD
    )

async def handle_image(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    
    # Identify photo or document image
    if update.message.photo:
        file = await update.message.photo[-1].get_file()
    elif update.message.document and update.message.document.mime_type.startswith('image/'):
        file = await update.message.document.get_file()
    else:
        return

    # Initialize user list if not exists
    if user_id not in USER_SESSIONS:
        USER_SESSIONS[user_id] = []

    # Save temp image
    count = len(USER_SESSIONS[user_id]) + 1
    img_path = f"temp_{user_id}_{count}_{file.file_id}.jpg"
    await file.download_to_drive(img_path)
    USER_SESSIONS[user_id].append(img_path)

    await update.message.reply_text(
        f"បានទទួលរូបភាពទី {count}! ផ្ញើររូបបន្ថែមទៀត ឬចុច '📄 Convert to PDF' ពេលរួចរាល់។",
        reply_markup=CONVERT_KEYBOARD
    )

async def convert_images_to_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    images = USER_SESSIONS.get(user_id, [])

    if not images:
        await update.message.reply_text("មិនមានរូបភាពសម្រាប់បំប្លែងទេ!", reply_markup=MAIN_KEYBOARD)
        return

    pdf_path = f"converted_images_{user_id}.pdf"
    await update.message.reply_text("កំពុងដំណើរការបង្កើត PDF...")

    try:
        # Convert all saved images into a single PDF
        with open(pdf_path, "wb") as f:
            f.write(img2pdf.convert(images))

        # Send back PDF
        with open(pdf_path, "rb") as f:
            await update.message.reply_document(
                document=f, 
                filename="combined_images.pdf",
                reply_markup=MAIN_KEYBOARD
            )
    except Exception as e:
        await update.message.reply_text(f"កើតមានកំហុស: {e}", reply_markup=MAIN_KEYBOARD)
    finally:
        clear_user_session(user_id)
        if os.path.exists(pdf_path):
            os.remove(pdf_path)

async def clear_images(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    clear_user_session(user_id)
    await update.message.reply_text("បានលុបរូបភាពចាស់ៗរួចរាល់!", reply_markup=MAIN_KEYBOARD)

async def handle_office_doc(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Converts .docx and .xlsx directly to PDF using LibreOffice"""
    doc = update.message.document
    filename = doc.file_name.lower()

    if not (filename.endswith('.docx') or filename.endswith('.xlsx')):
        await update.message.reply_text("សូមផ្ញើតែរូបភាព, File Word (.docx) ឬ Excel (.xlsx) ប៉ុណ្ណោះ!")
        return

    file = await doc.get_file()
    input_path = f"temp_{doc.file_id}_{doc.file_name}"
    
    try:
        await update.message.reply_text("កំពុងបំប្លែងឯកសារទៅជា PDF...")
        await file.download_to_drive(input_path)

        # Convert using LibreOffice command-line tool
        cmd = [
            "soffice",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            os.getcwd(),
            input_path
        ]

        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True
        )

        print("STDOUT:", result.stdout)
        print("STDERR:", result.stderr)

        if result.returncode != 0:
            await update.message.reply_text(
                f"Conversion failed:\n{result.stderr}"
            )
            return

        output_pdf = os.path.splitext(input_path)[0] + ".pdf"

        if os.path.exists(output_pdf):
            with open(output_pdf, "rb") as f:
                await update.message.reply_document(
                    document=f, 
                    filename=f"{os.path.splitext(doc.file_name)[0]}.pdf"
                )
        else:
            await update.message.reply_text("បរាជ័យក្នុងការបំប្លែង File!")

    except Exception as e:
        await update.message.reply_text(f"កើតមានកំហុស: {e}")

    finally:
        if os.path.exists(input_path):
            os.remove(input_path)
        output_pdf = os.path.splitext(input_path)[0] + ".pdf"
        if os.path.exists(output_pdf):
            os.remove(output_pdf)

def clear_user_session(user_id):
    """Helper function to clean up downloaded image files"""
    if user_id in USER_SESSIONS:
        for path in USER_SESSIONS[user_id]:
            if os.path.exists(path):
                os.remove(path)
        del USER_SESSIONS[user_id]

if __name__ == '__main__':
    app = ApplicationBuilder().token(TOKEN).build()

    # Handlers
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("help", help_command))
    
    # Handlers for Image batching
    app.add_handler(MessageHandler(filters.Regex('^📄 Convert to PDF$'), convert_images_to_pdf))
    app.add_handler(MessageHandler(filters.Regex('^❌ Clear Images$'), clear_images))
    app.add_handler(MessageHandler(filters.PHOTO | filters.Document.IMAGE, handle_image))
    
    # Handler for Word & Excel
    app.add_handler(MessageHandler(filters.Document.ALL, handle_office_doc))

    print("Bot is running...")
    app.run_polling()