import os
import io
import uuid
import logging
import tempfile
import subprocess
from pathlib import Path
from datetime import datetime

from PIL import Image
import img2pdf
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4, letter
from reportlab.lib.utils import ImageReader

from telegram import Update, Document, PhotoSize
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    filters,
    ContextTypes,
)

# ============================================================
# CONFIGURATION
# ============================================================
BOT_TOKEN = "8765344769:AAHtiQI0DcnOAYdKfixlkG4xpHbuXBUyZsg"  # <-- Replace with your bot token
MAX_FILE_SIZE_MB = 50  # Max file size to download (Telegram allows up to 50MB)
ALLOWED_EXTENSIONS = {
    # Images
    ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tiff", ".tif", ".webp",
    # Documents
    ".pdf", ".docx", ".doc", ".odt", ".txt", ".rtf",
    ".xlsx", ".xls", ".ods", ".csv",
    ".pptx", ".ppt", ".odp",
    # Other files (embedded as raw content)
    ".html", ".htm",
}
# Video extensions to explicitly block
BLOCKED_EXTENSIONS = {".mp4", ".avi", ".mkv", ".mov", ".wmv", ".flv", ".webm", ".m4v", ".mpg", ".mpeg", ".3gp"}

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s", level=logging.INFO
)
logger = logging.getLogger(__name__)

# Per-user session storage: {chat_id: [list of (file_path, file_ext, message_id)]}
user_sessions = {}

# ============================================================
# HELPERS
# ============================================================

def get_extension(filename: str) -> str:
    """Extract lowercase file extension."""
    _, ext = os.path.splitext(filename)
    return ext.lower()


def get_session_dir(chat_id: int) -> Path:
    """Get/create a temp directory for this user's session."""
    session_dir = Path(tempfile.gettempdir()) / f"telegram_pdf_bot_{chat_id}"
    session_dir.mkdir(parents=True, exist_ok=True)
    return session_dir


def is_image_file(ext: str) -> bool:
    """Check if extension belongs to an image type."""
    return ext in {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tiff", ".tif", ".webp"}


def is_document_file(ext: str) -> bool:
    """Check if extension belongs to a document that needs conversion."""
    doc_exts = {".docx", ".doc", ".odt", ".rtf", ".txt",
                ".xlsx", ".xls", ".ods", ".csv",
                ".pptx", ".ppt", ".odp",
                ".html", ".htm"}
    return ext in doc_exts


def convert_to_pdf(input_path: Path, ext: str) -> Path | None:
    """
    Convert a non-image, non-PDF file to PDF.
    Returns the path to the converted PDF, or None on failure.
    """
    output_path = input_path.with_suffix(".pdf")

    # --- Plain text files ---
    if ext in {".txt", ".csv", ".html", ".htm", ".rtf"}:
        try:
            with open(input_path, "r", encoding="utf-8", errors="replace") as f:
                text = f.read()
            c = canvas.Canvas(str(output_path), pagesize=A4)
            width, height = A4
            margin = 40
            y = height - margin
            line_height = 14
            for line in text.splitlines():
                if y < margin:
                    c.showPage()
                    y = height - margin
                # Truncate long lines
                while len(line) > 100:
                    c.drawString(margin, y, line[:100])
                    line = line[100:]
                    y -= line_height
                    if y < margin:
                        c.showPage()
                        y = height - margin
                c.drawString(margin, y, line)
                y -= line_height
            c.save()
            return output_path
        except Exception as e:
            logger.error(f"Failed to convert text file {input_path}: {e}")
            return None

    # --- Office documents (DOCX, XLSX, PPTX, etc.) via LibreOffice ---
    try:
        result = subprocess.run(
            [
                "libreoffice", "--headless", "--convert-to", "pdf",
                "--outdir", str(input_path.parent),
                str(input_path),
            ],
            capture_output=True,
            text=True,
            timeout=60,
        )
        if result.returncode == 0 and output_path.exists():
            return output_path
        else:
            logger.error(f"LibreOffice failed: {result.stderr}")
            # Fallback: embed as plain text extraction
            return convert_docx_fallback(input_path, ext, output_path)
    except FileNotFoundError:
        logger.warning("LibreOffice not installed. Using fallback for documents.")
        return convert_docx_fallback(input_path, ext, output_path)
    except subprocess.TimeoutExpired:
        logger.error(f"LibreOffice timed out on {input_path}")
        return None
    except Exception as e:
        logger.error(f"Unexpected error converting {input_path}: {e}")
        return None


def convert_docx_fallback(input_path: Path, ext: str, output_path: Path) -> Path | None:
    """
    Fallback: try to read text from common formats and create a simple PDF.
    """
    text = ""
    try:
        if ext == ".docx":
            # Try python-docx if installed
            try:
                from docx import Document
                doc = Document(str(input_path))
                text = "\n".join(p.text for p in doc.paragraphs)
            except ImportError:
                text = f"[File: {input_path.name}]\n[Format: DOCX - Install python-docx or LibreOffice for full conversion]"
        elif ext in {".xlsx", ".xls"}:
            try:
                import openpyxl
                wb = openpyxl.load_workbook(str(input_path), read_only=True)
                for sheet in wb.sheetnames:
                    ws = wb[sheet]
                    text += f"\n--- Sheet: {sheet} ---\n"
                    for row in ws.iter_rows(values_only=True):
                        text += "\t".join(str(cell) if cell is not None else "" for cell in row) + "\n"
                wb.close()
            except ImportError:
                text = f"[File: {input_path.name}]\n[Format: Spreadsheet - Install openpyxl or LibreOffice for full conversion]"
        elif ext in {".pptx", ".ppt"}:
            try:
                from pptx import Presentation
                prs = Presentation(str(input_path))
                for slide in prs.slides:
                    text += "\n--- Slide ---\n"
                    for shape in slide.shapes:
                        if hasattr(shape, "text"):
                            text += shape.text + "\n"
            except ImportError:
                text = f"[File: {input_path.name}]\n[Format: Presentation - Install python-pptx or LibreOffice for full conversion]"
        elif ext == ".odt":
            text = f"[File: {input_path.name}]\n[Format: ODT - Install LibreOffice for full conversion]"
        elif ext == ".ods":
            text = f"[File: {input_path.name}]\n[Format: ODS - Install LibreOffice for full conversion]"
        elif ext == ".odp":
            text = f"[File: {input_path.name}]\n[Format: ODP - Install LibreOffice for full conversion]"
        else:
            # Try to read raw text
            try:
                with open(input_path, "r", encoding="utf-8", errors="replace") as f:
                    text = f.read()[:50000]
            except:
                text = f"[File: {input_path.name}]\n[Could not extract text content]"

        c = canvas.Canvas(str(output_path), pagesize=A4)
        width, height = A4
        margin = 40
        y = height - margin
        line_height = 14
        for line in text.splitlines():
            if y < margin:
                c.showPage()
                y = height - margin
            # Truncate long lines
            while len(line) > 100:
                c.drawString(margin, y, line[:100])
                line = line[100:]
                y -= line_height
                if y < margin:
                    c.showPage()
                    y = height - margin
            c.drawString(margin, y, line)
            y -= line_height
        c.save()
        return output_path
    except Exception as e:
        logger.error(f"Fallback conversion failed for {input_path}: {e}")
        return None


def build_pdf(chat_id: int) -> Path | None:
    """
    Merge all collected files into a single PDF in order of receipt.
    Returns the path to the final PDF.
    """
    files = user_sessions.get(chat_id, [])
    if not files:
        return None

    session_dir = get_session_dir(chat_id)
    output_pdf = session_dir / f"compiled_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"

    # Stage 1: Convert all non-PDF files to individual PDFs
    converted_files = []
    for file_path, ext, msg_id in files:
        fpath = Path(file_path)

        if not fpath.exists():
            logger.warning(f"File not found: {fpath}, skipping.")
            continue

        if ext == ".pdf":
            # Already PDF, use directly
            converted_files.append(fpath)
        elif is_image_file(ext):
            # Convert image to PDF via img2pdf (lossless for JPEG/PNG)
            try:
                img_pdf = fpath.with_suffix(f".img_{msg_id}.pdf")
                with open(img_pdf, "wb") as f:
                    f.write(img2pdf.convert(str(fpath)))
                converted_files.append(img_pdf)
            except Exception as e:
                logger.error(f"img2pdf failed for {fpath}: {e}")
                # Fallback: use Pillow
                try:
                    img_pdf = fpath.with_suffix(f".img_pil_{msg_id}.pdf")
                    img = Image.open(fpath)
                    if img.mode == "RGBA":
                        img = img.convert("RGB")
                    img.save(img_pdf, "PDF", resolution=150)
                    converted_files.append(img_pdf)
                except Exception as e2:
                    logger.error(f"Pillow fallback also failed: {e2}")
        else:
            # Document -> PDF conversion
            pdf_path = convert_to_pdf(fpath, ext)
            if pdf_path and pdf_path.exists():
                converted_files.append(pdf_path)

    if not converted_files:
        return None

    # Stage 2: Merge all PDFs
    if len(converted_files) == 1:
        # Single file — just copy/rename it
        converted_files[0].rename(output_pdf)
        return output_pdf

    try:
        from PyPDF2 import PdfMerger
        merger = PdfMerger()
        for pf in converted_files:
            try:
                merger.append(str(pf))
            except Exception as e:
                logger.error(f"Failed to append {pf}: {e}")
        merger.write(str(output_pdf))
        merger.close()
        return output_pdf
    except ImportError:
        # Fallback: use pdfcat or subprocess with pdfunite
        try:
            args = ["pdfunite"] + [str(p) for p in converted_files] + [str(output_pdf)]
            subprocess.run(args, capture_output=True, check=True, timeout=30)
            return output_pdf
        except (FileNotFoundError, subprocess.CalledProcessError, subprocess.TimeoutExpired):
            # Last resort: use reportlab to embed pages (simplified)
            logger.error("No PDF merger available (install PyPDF2 or poppler-utils)")
            # Just return the first PDF
            converted_files[0].rename(output_pdf)
            return output_pdf


def cleanup_session(chat_id: int):
    """Remove all temp files for a user session."""
    session_dir = get_session_dir(chat_id)
    if session_dir.exists():
        for f in session_dir.iterdir():
            try:
                f.unlink()
            except Exception as e:
                logger.warning(f"Could not delete {f}: {e}")
        try:
            session_dir.rmdir()
        except:
            pass
    user_sessions.pop(chat_id, None)

# ============================================================
# HANDLERS
# ============================================================

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Send a welcome message explaining how the bot works."""
    await update.message.reply_text(
        "🤖 **File-to-PDF Bot**\n\n"
        "Send me any files (photos, documents, spreadsheets, text files, etc.) "
        "and I'll compile them all into a single PDF in the order received.\n\n"
        "📌 **Tips:**\n"
        "• Send files **one by one** for best arrangement.\n"
        "• You can also send multiple files at once — they'll be ordered by arrival.\n"
        "• ❌ Videos are not supported.\n"
        "• Use `/compile` to generate the PDF when you're done.\n"
        "• Use `/clear` to reset and start over.\n"
        "• Use `/status` to see how many files you've sent.\n\n"
        "_Supported formats: JPG, PNG, GIF, BMP, TIFF, WEBP, PDF, DOCX, DOC, "
        "ODT, TXT, RTF, XLSX, XLS, ODS, CSV, PPTX, PPT, ODP, HTML_",
        parse_mode="Markdown",
    )


async def status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Show how many files the user has queued."""
    chat_id = update.effective_chat.id
    files = user_sessions.get(chat_id, [])
    if not files:
        await update.message.reply_text("📂 No files in queue yet. Send some files first!")
    else:
        await update.message.reply_text(
            f"📂 You have **{len(files)} file(s)** in the queue.\n"
            "Use `/compile` to generate the PDF.",
            parse_mode="Markdown",
        )


async def clear(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Clear the user's session and delete all temp files."""
    chat_id = update.effective_chat.id
    cleanup_session(chat_id)
    await update.message.reply_text("🗑️ Queue cleared! Start sending files again.")


async def handle_file(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """
    Handle incoming files: photos, documents, and other attachments.
    Excludes videos.
    """
    chat_id = update.effective_chat.id

    # --- Determine what was sent ---
    file_obj = None
    file_ext = None
    custom_filename = None

    # Case 1: Document (any file sent as attachment)
    if update.message.document:
        doc: Document = update.message.document
        file_obj = doc
        custom_filename = doc.file_name or f"document_{doc.file_id}"
        file_ext = get_extension(custom_filename)

        # Block videos sent as documents
        if file_ext in BLOCKED_EXTENSIONS:
            await update.message.reply_text(
                "❌ Videos are not supported. Please send images or documents only."
            )
            return

    # Case 2: Photo (compressed image)
    elif update.message.photo:
        # Get the largest photo size available
        photos: list[PhotoSize] = update.message.photo
        file_obj = photos[-1]  # Largest size
        custom_filename = f"photo_{file_obj.file_id}.jpg"
        file_ext = ".jpg"

    # Case 3: Not a supported file type
    else:
        return

    # Validate extension
    if file_ext not in ALLOWED_EXTENSIONS and not is_image_file(file_ext) and file_ext != ".pdf":
        # If extension is unknown but it's a document, still allow it
        if not update.message.document:
            await update.message.reply_text(
                f"❌ File type `{file_ext}` is not supported.\n"
                "Supported: images, PDF, DOCX, XLSX, PPTX, TXT, and more.",
                parse_mode="Markdown",
            )
            return

    # --- Download the file ---
    try:
        new_file = await file_obj.get_file()
        file_size = new_file.file_size if hasattr(new_file, 'file_size') else 0
        if file_size and file_size > MAX_FILE_SIZE_MB * 1024 * 1024:
            await update.message.reply_text(
                f"❌ File too large ({file_size / 1024 / 1024:.1f} MB). Max: {MAX_FILE_SIZE_MB} MB."
            )
            return

        session_dir = get_session_dir(chat_id)
        unique_name = f"{uuid.uuid4().hex}{file_ext}"
        file_path = session_dir / unique_name

        await new_file.download_to_drive(custom_path=str(file_path))

        # Store in session
        if chat_id not in user_sessions:
            user_sessions[chat_id] = []
        user_sessions[chat_id].append((str(file_path), file_ext, update.message.message_id))

        count = len(user_sessions[chat_id])
        await update.message.reply_text(
            f"✅ Received: `{custom_filename or file_path.name}`\n"
            f"📂 Total files in queue: **{count}**\n"
            f"Use `/compile` to generate the PDF or keep sending more.",
            parse_mode="Markdown",
        )

    except Exception as e:
        logger.error(f"Download failed for chat {chat_id}: {e}")
        await update.message.reply_text("❌ Failed to download the file. Please try again.")


async def compile_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Compile all queued files into a single PDF and send it."""
    chat_id = update.effective_chat.id
    files = user_sessions.get(chat_id, [])

    if not files:
        await update.message.reply_text(
            "❌ No files in queue. Send some files first!"
        )
        return

    await update.message.reply_text(
        f"🔄 Compiling **{len(files)} file(s)** into PDF...\n"
        "This may take a moment depending on file sizes.",
        parse_mode="Markdown",
    )

    try:
        pdf_path = build_pdf(chat_id)
        if pdf_path and pdf_path.exists():
            file_size_mb = pdf_path.stat().st_size / (1024 * 1024)
            if file_size_mb > 50:
                await update.message.reply_text(
                    f"⚠️ The PDF is **{file_size_mb:.1f} MB**, "
                    "which exceeds Telegram's 50MB send limit.\n"
                    "Try splitting into smaller batches with `/clear` first.",
                    parse_mode="Markdown",
                )
            else:
                with open(pdf_path, "rb") as f:
                    await update.message.reply_document(
                        document=f,
                        filename=f"compiled_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf",
                        caption=f"✅ Compiled PDF from {len(files)} file(s)",
                    )
                # Cleanup after successful send
                cleanup_session(chat_id)
                await update.message.reply_text(
                    "✅ PDF sent successfully! Queue has been cleared.\n"
                    "Send more files or use `/start` for instructions.",
                    parse_mode="Markdown",
                )
        else:
            await update.message.reply_text(
                "❌ Failed to create PDF. The files may be corrupted or unsupported.\n"
                "Try `/clear` and send the files again."
            )
    except Exception as e:
        logger.error(f"PDF compilation failed for chat {chat_id}: {e}")
        await update.message.reply_text(
            f"❌ An error occurred during compilation: {str(e)[:100]}\n"
            "Try `/clear` and start again."
        )


async def error_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Log errors."""
    logger.error(f"Update {update} caused error {context.error}")


# ============================================================
# MAIN
# ============================================================

def main():
    """Start the bot."""
    if BOT_TOKEN == "YOUR_BOT_TOKEN_HERE":
        print("=" * 60)
        print("ERROR: You must set your BOT_TOKEN in the script!")
        print("Get a token from @BotFather on Telegram.")
        print("=" * 60)
        return

    # Create the Application
    app = Application.builder().token(BOT_TOKEN).build()

    # Register handlers
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("compile", compile_pdf))
    app.add_handler(CommandHandler("status", status))
    app.add_handler(CommandHandler("clear", clear))

    # Handle documents and photos
    app.add_handler(MessageHandler(
        filters.Document.ALL | filters.PHOTO,
        handle_file
    ))

    # Log errors
    app.add_error_handler(error_handler)

    # Print startup info
    print("🤖 File-to-PDF Bot is running...")
    print("   Press Ctrl+C to stop.")

    # Start polling
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()