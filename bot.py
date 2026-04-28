import os
import img2pdf
from telegram import Update, ReplyKeyboardMarkup
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, filters, ContextTypes

# Replace with your actual token
TOKEN = '8704916728:AAH51eDRcT4aPc39BmlfbGEXMD4MnTdmzjQ' 

# Simple button layout
keyboard = [['/start', '/help']]
markup = ReplyKeyboardMarkup(keyboard, resize_keyboard=True)

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Hi! I'm your Image to PDF bot. 🖼️➡️📄\n\n"
        "Just send me a photo, and I'll convert it for you.",
        reply_markup=markup
    )

async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Usage:\n1. Send a photo (as a photo or uncompressed file).\n"
        "2. Wait a few seconds.\n3. Receive your PDF!",
        reply_markup=markup
    )

async def handle_image(update: Update, context: ContextTypes.DEFAULT_TYPE):
    # Check if user sent a Photo or a Document (image)
    if update.message.photo:
        file = await update.message.photo[-1].get_file()
    elif update.message.document and update.message.document.mime_type.startswith('image/'):
        file = await update.message.document.get_file()
    else:
        await update.message.reply_text("Please send a valid image file!")
        return

    # Define paths
    img_path = f"temp_{file.file_id}.jpg"
    pdf_path = f"converted_{file.file_id}.pdf"

    try:
        await update.message.reply_text("Converting... ⏳")
        
        # Download
        await file.download_to_drive(img_path)

        # Convert
        with open(pdf_path, "wb") as f:
            f.write(img2pdf.convert(img_path))

        # Send back
        with open(pdf_path, "rb") as f:
            await update.message.reply_document(document=f, filename="your_file.pdf")

    except Exception as e:
        await update.message.reply_text(f"An error occurred: {e}")
    
    finally:
        # Cleanup
        if os.path.exists(img_path): os.remove(img_path)
        if os.path.exists(pdf_path): os.remove(pdf_path)

if __name__ == '__main__':
    app = ApplicationBuilder().token(TOKEN).build()
    
    # Handlers
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("help", help_command))
    app.add_handler(MessageHandler(filters.PHOTO | filters.Document.IMAGE, handle_image))
    
    print("Bot is running...")
    app.run_polling()