import os
import asyncio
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
MAIN_KEYBOARD = ReplyKeyboardMarkup([['/start', '/help', '/about']], resize_keyboard=True)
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
        "• ឬ ផ្ញើឯកសារ Word (.docx), Excel (.xlsx) ឬ PowerPoint (.pptx) ដើម្បីបំប្លែងទៅជា PDF",
        reply_markup=MAIN_KEYBOARD
    )

async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "របៀបប្រើប្រាស់:\n"
        "1. ផ្ញើររូបភាពមួយ ឬច្រើនរូប\n"
        "2. ចុច '📄 Convert to PDF' ដើម្បីរួមបញ្ចូលជារូបតែមួយ\n"
        "3. ឬ ផ្ញើឯកសារ Word (.docx) / Excel (.xlsx) / PowerPoint (.pptx) ភ្លាមៗ!",
        reply_markup=MAIN_KEYBOARD
    )
async def about_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "អំពី​ Converter Bot :\n"
        "1. ផ្ញើររូបភាពមួយ ឬច្រើនរូប\n"
        "2. ចុច '📄 Convert to PDF' ដើម្បីរួមបញ្ចូលជារូបតែមួយ\n"
        "3. ឬ ផ្ញើឯកសារ Word (.docx) / Excel (.xlsx) / PowerPoint (.pptx) ភ្លាមៗ!",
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
        # Convert all saved images into a single PDF asynchronously
        pdf_bytes = await asyncio.to_thread(img2pdf.convert, images)
        with open(pdf_path, "wb") as f:
            f.write(pdf_bytes)

        # Send back PDF
        with open(pdf_path, "rb") as f:
            await update.message.reply_document(
                document=f, 
                filename="combined_images.pdf",
                reply_markup=MAIN_KEYBOARD,
                read_timeout=300,
                write_timeout=300
            )
    except Exception as e:
        await update.message.reply_text(f"កើតមានកំហុស: {e}", reply_markup=MAIN_KEYBOARD)
    finally:
        clear_user_session(user_id)
        if os.path.exists(pdf_path):
            try:
                os.remove(pdf_path)
            except Exception:
                pass

async def clear_images(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    clear_user_session(user_id)
    await update.message.reply_text("បានលុបរូបភាពចាស់ៗរួចរាល់!", reply_markup=MAIN_KEYBOARD)

def convert_to_pdf_sync(input_path: str, output_dir: str) -> str:
    """
    Converts Word, Excel, and PowerPoint documents (.docx, .doc, .xlsx, .xls, .pptx, .ppt) to PDF.
    Attempts MS Office COM automation on Windows first for fast conversion (~1-3s),
    falling back to LibreOffice soffice if COM is unavailable or fails.
    """
    abs_input = os.path.abspath(input_path)
    abs_output_dir = os.path.abspath(output_dir)
    filename = os.path.basename(abs_input)
    ext = os.path.splitext(filename)[1].lower()
    base_name = os.path.splitext(filename)[0]
    output_pdf = os.path.join(abs_output_dir, f"{base_name}.pdf")

    # Fast COM conversion on Windows if MS Office is installed
    if os.name == 'nt':
        try:
            import pythoncom
            import win32com.client
            pythoncom.CoInitialize()
            try:
                if ext in ('.pptx', '.ppt'):
                    ppt_app = win32com.client.Dispatch("PowerPoint.Application")
                    pres = ppt_app.Presentations.Open(abs_input, True, False, False)
                    pres.SaveAs(output_pdf, 32)
                    pres.Close()
                    ppt_app.Quit()
                    if os.path.exists(output_pdf):
                        return output_pdf
                elif ext in ('.docx', '.doc'):
                    word_app = win32com.client.Dispatch("Word.Application")
                    word_app.Visible = False
                    doc = word_app.Documents.Open(abs_input, ReadOnly=True)
                    doc.SaveAs(output_pdf, FileFormat=17)
                    doc.Close()
                    word_app.Quit()
                    if os.path.exists(output_pdf):
                        return output_pdf
                elif ext in ('.xlsx', '.xls'):
                    excel_app = win32com.client.Dispatch("Excel.Application")
                    excel_app.Visible = False
                    wb = excel_app.Workbooks.Open(abs_input, ReadOnly=True)
                    wb.ExportAsFixedFormat(0, output_pdf)
                    wb.Close(False)
                    excel_app.Quit()
                    if os.path.exists(output_pdf):
                        return output_pdf
            finally:
                pythoncom.CoUninitialize()
        except Exception as com_err:
            print(f"COM conversion failed, falling back to LibreOffice: {com_err}")

    # Fallback to LibreOffice
    soffice_cmd = shutil.which("soffice") or "soffice"
    cmd = [
        soffice_cmd,
        "--headless",
        "--invisible",
        "--nodefault",
        "--nofirststartwizard",
        "--nolockcheck",
        "--nologo",
        "--norestore",
        "--convert-to",
        "pdf",
        "--outdir",
        abs_output_dir,
        abs_input
    ]

    result = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    print("LibreOffice STDOUT:", result.stdout)
    print("LibreOffice STDERR:", result.stderr)

    if os.path.exists(output_pdf):
        return output_pdf

    raise RuntimeError(f"Conversion failed. STDOUT: {result.stdout} STDERR: {result.stderr}")

async def handle_office_doc(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Converts Word, Excel, and PowerPoint documents (.docx, .doc, .xlsx, .xls, .pptx, .ppt) directly to PDF"""
    doc = update.message.document
    if not doc or not doc.file_name:
        return

    filename = doc.file_name.lower()

    if not filename.endswith(('.docx', '.doc', '.xlsx', '.xls', '.pptx', '.ppt')):
        await update.message.reply_text("សូមផ្ញើតែរូបភាព, File Word (.docx), Excel (.xlsx) ឬ PowerPoint (.pptx) ប៉ុណ្ណោះ!")
        return

    input_path = f"temp_{doc.file_id}_{doc.file_name}"
    output_pdf = None
    status_msg = await update.message.reply_text("កំពុងបំប្លែងឯកសារទៅជា PDF...")

    try:
        file = await doc.get_file(read_timeout=300, write_timeout=300)
        await file.download_to_drive(input_path, read_timeout=300, write_timeout=300)

        # Convert in background thread so asyncio loop is never blocked
        output_pdf = await asyncio.to_thread(convert_to_pdf_sync, input_path, os.getcwd())

        if output_pdf and os.path.exists(output_pdf):
            with open(output_pdf, "rb") as f:
                await update.message.reply_document(
                    document=f, 
                    filename=f"{os.path.splitext(doc.file_name)[0]}.pdf",
                    read_timeout=300,
                    write_timeout=300
                )
            try:
                await status_msg.delete()
            except Exception:
                pass
        else:
            await update.message.reply_text("បរាជ័យក្នុងការបំប្លែង File!")

    except Exception as e:
        print(f"Error handling document: {e}")
        await update.message.reply_text(f"កើតមានកំហុស: {e}")

    finally:
        if os.path.exists(input_path):
            try:
                os.remove(input_path)
            except Exception:
                pass
        if output_pdf and os.path.exists(output_pdf):
            try:
                os.remove(output_pdf)
            except Exception:
                pass

def clear_user_session(user_id):
    """Helper function to clean up downloaded image files"""
    if user_id in USER_SESSIONS:
        for path in USER_SESSIONS[user_id]:
            if os.path.exists(path):
                os.remove(path)
        del USER_SESSIONS[user_id]

if __name__ == '__main__':
    app = (
        ApplicationBuilder()
        .token(TOKEN)
        .read_timeout(300)
        .write_timeout(300)
        .connect_timeout(60)
        .pool_timeout(60)
        .build()
    )

    # Handlers
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("help", help_command))
    app.add_handler(CommandHandler("about", about_command))
    
    # Handlers for Image batching
    app.add_handler(MessageHandler(filters.Regex('^📄 Convert to PDF$'), convert_images_to_pdf))
    app.add_handler(MessageHandler(filters.Regex('^❌ Clear Images$'), clear_images))
    app.add_handler(MessageHandler(filters.PHOTO | filters.Document.IMAGE, handle_image))
    
    # Handler for Office Documents (Word, Excel, PowerPoint)
    app.add_handler(MessageHandler(filters.Document.ALL, handle_office_doc))

    print("Bot is running...")
    app.run_polling()
