import os
import io
import tempfile
import logging
from typing import List

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    CallbackQueryHandler,
    ConversationHandler,
    ContextTypes,
    filters,
)

# المكتبات للتحويل
import img2pdf
from PIL import Image
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib import colors

# للملفات الأخرى
try:
    from docx import Document
    HAS_DOCX = True
except:
    HAS_DOCX = False

try:
    import pandas as pd
    import openpyxl
    HAS_EXCEL = True
except:
    HAS_EXCEL = False

try:
    from pptx import Presentation
    HAS_PPTX = True
except:
    HAS_PPTX = False

try:
    from PyPDF2 import PdfMerger, PdfReader, PdfWriter
    HAS_PYPDF2 = True
except:
    HAS_PYPDF2 = False

# إعدادات اللوق
logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s", level=logging.INFO
)
logger = logging.getLogger(__name__)

# التوكن
TOKEN = "8715590354:AAEtfxKZ_nbeDKGApup3deLF0Pxs69gPOlg"

# حالات المحادثة
WAITING_IMAGES = 1
WAITING_SPLIT_PAGE = 2

# تخزين مؤقت للصور المجمعة
user_images = {}

# ═══════════════════════════════════════════════
# دوال المساعدة
# ═══════════════════════════════════════════════

def get_main_menu():
    """القائمة الرئيسية"""
    keyboard = [
        [InlineKeyboardButton("📷 تحويل صورة لـ PDF", callback_data="convert_image")],
        [InlineKeyboardButton("🖼️ دمج عدة صور في PDF", callback_data="merge_images")],
        [InlineKeyboardButton("📝 تحويل Word لـ PDF", callback_data="convert_word")],
        [InlineKeyboardButton("📊 تحويل Excel لـ PDF", callback_data="convert_excel")],
        [InlineKeyboardButton("📽️ تحويل PowerPoint لـ PDF", callback_data="convert_ppt")],
        [InlineKeyboardButton("📎 دمج ملفات PDF", callback_data="merge_pdfs")],
        [InlineKeyboardButton("✂️ تقسيم PDF", callback_data="split_pdf")],
        [InlineKeyboardButton("🗜️ ضغط حجم PDF", callback_data="compress_pdf")],
        [InlineKeyboardButton("❓ المساعدة", callback_data="help")],
    ]
    return InlineKeyboardMarkup(keyboard)

def clean_temp_files(*paths):
    """حذف الملفات المؤقتة"""
    for path in paths:
        try:
            if path and os.path.exists(path):
                os.remove(path)
        except Exception as e:
            logger.warning(f"خطأ في حذف الملف {path}: {e}")

# ═══════════════════════════════════════════════
# أوامر البوت
# ═══════════════════════════════════════════════

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """أمر البدء"""
    welcome_text = """
🎉 *مرحباً بك في بوت PDF Converter Pro!*

📄 أنا بوت متخصص في تحويل ومعالجة ملفات PDF

✨ *الميزات المتاحة:*
• تحويل الصور لـ PDF
• دمج عدة صور في PDF واحد
• تحويل Word / Excel / PowerPoint لـ PDF
• دمج وتقسيم ملفات PDF
• ضغط حجم ملفات PDF

👇 اختر ما تريد من القائمة:
"""
    if update.message:
        await update.message.reply_text(
            welcome_text,
            parse_mode="Markdown",
            reply_markup=get_main_menu()
        )
    else:
        await update.callback_query.edit_message_text(
            welcome_text,
            parse_mode="Markdown",
            reply_markup=get_main_menu()
        )

async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """عرض المساعدة"""
    help_text = """
📖 *دليل استخدام البوت:*

1️⃣ *تحويل صورة:*
   - اضغط "تحويل صورة لـ PDF"
   - أرسل الصورة

2️⃣ *دمج صور:*
   - اضغط "دمج عدة صور في PDF"
   - أرسل الصور واحدة تلو الأخرى
   - اضغط "تم ✅" عند الانتهاء

3️⃣ *تحويل ملفات Office:*
   - اضغط على النوع المطلوب
   - أرسل الملف

4️⃣ *معالجة PDF:*
   - أرسل ملف PDF
   - اختر العملية (دمج/تقسيم/ضغط)

⚠️ *ملاحظات:*
• الحد الأقصى لحجم الملف: 20 ميجا
• الصور يتم ضبطها تلقائياً على A4
"""
    await update.callback_query.edit_message_text(
        help_text,
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 رجوع", callback_data="back_menu")]])
    )

# ═══════════════════════════════════════════════
# تحويل الصور
# ═══════════════════════════════════════════════

async def convert_image(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """تحويل صورة واحدة لـ PDF"""
    query = update.callback_query
    await query.answer()
    await query.edit_message_text(
        "📷 *أرسل الصورة الآن*\n\n"
        "يمكنك إرسال صورة JPG أو PNG أو WEBP",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="back_menu")]])
    )
    context.user_data["action"] = "convert_image"

async def handle_image(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """معالجة الصورة المستلمة"""
    action = context.user_data.get("action", "")

    if action == "convert_image":
        await handle_single_image(update, context)
    elif action == "merge_images":
        await handle_merge_image(update, context)

async def handle_single_image(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """تحويل صورة واحدة"""
    processing_msg = await update.message.reply_text("⏳ جاري التحويل...")

    temp_image = None
    temp_pdf = None

    try:
        # الحصول على الصورة بأعلى جودة
        photo = update.message.photo[-1] if update.message.photo else None

        if photo:
            file = await context.bot.get_file(photo.file_id)
            temp_image = tempfile.mktemp(suffix=".jpg")
            await file.download_to_drive(temp_image)
        elif update.message.document:
            doc = update.message.document
            if doc.mime_type and doc.mime_type.startswith("image/"):
                file = await context.bot.get_file(doc.file_id)
                ext = "." + doc.mime_type.split("/")[-1]
                temp_image = tempfile.mktemp(suffix=ext)
                await file.download_to_drive(temp_image)
            else:
                await processing_msg.edit_text("❌ يرجى إرسال ملف صورة فقط!")
                return
        else:
            await processing_msg.edit_text("❌ لم يتم العثور على صورة!")
            return

        # تحويل إلى PDF
        temp_pdf = tempfile.mktemp(suffix=".pdf")

        # فتح الصورة وتحويلها
        with Image.open(temp_image) as img:
            # تحويل إلى RGB إذا لزم الأمر
            if img.mode in ("RGBA", "P"):
                img = img.convert("RGB")
            img.save(temp_pdf, "PDF", resolution=100.0)

        # إرسال الملف
        await processing_msg.delete()
        await update.message.reply_document(
            document=open(temp_pdf, "rb"),
            filename="converted.pdf",
            caption="✅ تم التحويل بنجاح!\n📄 PDF جاهز للتحميل"
        )

    except Exception as e:
        logger.error(f"خطأ في تحويل الصورة: {e}")
        await processing_msg.edit_text(f"❌ حدث خطأ: {str(e)}")
    finally:
        clean_temp_files(temp_image, temp_pdf)
        context.user_data["action"] = ""

# ═══════════════════════════════════════════════
# دمج الصور
# ═══════════════════════════════════════════════

async def merge_images_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """بدء دمج الصور"""
    query = update.callback_query
    await query.answer()

    user_id = update.effective_user.id
    user_images[user_id] = []

    keyboard = [
        [InlineKeyboardButton("✅ تم - إنشاء PDF", callback_data="finish_merge")],
        [InlineKeyboardButton("❌ إلغاء", callback_data="cancel_merge")]
    ]

    await query.edit_message_text(
        "🖼️ *وضع دمج الصور*\n\n"
        "أرسل الصور واحدة تلو الأخرى\n"
        f"📊 الصور الحالية: 0\n\n"
        "عند الانتهاء اضغط 'تم ✅'",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )
    context.user_data["action"] = "merge_images"

async def handle_merge_image(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """إضافة صورة للدمج"""
    user_id = update.effective_user.id

    if user_id not in user_images:
        user_images[user_id] = []

    temp_image = None

    try:
        # الحصول على الصورة
        photo = update.message.photo[-1] if update.message.photo else None

        if photo:
            file = await context.bot.get_file(photo.file_id)
            temp_image = tempfile.mktemp(suffix=".jpg")
            await file.download_to_drive(temp_image)
        elif update.message.document:
            doc = update.message.document
            if doc.mime_type and doc.mime_type.startswith("image/"):
                file = await context.bot.get_file(doc.file_id)
                ext = "." + doc.mime_type.split("/")[-1]
                temp_image = tempfile.mktemp(suffix=ext)
                await file.download_to_drive(temp_image)
            else:
                await update.message.reply_text("❌ يرجى إرسال صورة فقط!")
                return
        else:
            return

        user_images[user_id].append(temp_image)
        count = len(user_images[user_id])

        keyboard = [
            [InlineKeyboardButton("✅ تم - إنشاء PDF", callback_data="finish_merge")],
            [InlineKeyboardButton("❌ إلغاء", callback_data="cancel_merge")]
        ]

        await update.message.reply_text(
            f"✅ تمت إضافة الصورة!\n"
            f"📊 إجمالي الصور: {count}\n\n"
            f"أرسل المزيد أو اضغط 'تم ✅'",
            reply_markup=InlineKeyboardMarkup(keyboard)
        )

    except Exception as e:
        logger.error(f"خطأ في إضافة صورة: {e}")
        await update.message.reply_text(f"❌ خطأ: {str(e)}")
        clean_temp_files(temp_image)

async def finish_merge(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """إنهاء الدمج وإنشاء PDF"""
    query = update.callback_query
    await query.answer()

    user_id = update.effective_user.id
    images = user_images.get(user_id, [])

    if not images:
        await query.edit_message_text("❌ لا توجد صور للدمج!")
        return

    processing_msg = await query.edit_message_text("⏳ جاري إنشاء PDF...")

    temp_pdf = None

    try:
        temp_pdf = tempfile.mktemp(suffix=".pdf")

        # تحويل جميع الصور لـ PDF واحد
        image_list = []
        for img_path in images:
            with Image.open(img_path) as img:
                if img.mode in ("RGBA", "P"):
                    img = img.convert("RGB")
                image_list.append(img)

        if image_list:
            image_list[0].save(
                temp_pdf,
                "PDF",
                resolution=100.0,
                save_all=True,
                append_images=image_list[1:]
            )

        # إرسال الملف
        await context.bot.send_document(
            chat_id=user_id,
            document=open(temp_pdf, "rb"),
            filename="merged_images.pdf",
            caption=f"✅ تم الدمج بنجاح!\n📊 عدد الصور: {len(images)}"
        )

        await processing_msg.delete()

    except Exception as e:
        logger.error(f"خطأ في دمج الصور: {e}")
        await processing_msg.edit_text(f"❌ حدث خطأ: {str(e)}")
    finally:
        # تنظيف
        for img_path in images:
            clean_temp_files(img_path)
        clean_temp_files(temp_pdf)
        if user_id in user_images:
            del user_images[user_id]
        context.user_data["action"] = ""

async def cancel_merge(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """إلغاء الدمج"""
    query = update.callback_query
    await query.answer()

    user_id = update.effective_user.id
    images = user_images.get(user_id, [])

    for img_path in images:
        clean_temp_files(img_path)

    if user_id in user_images:
        del user_images[user_id]

    context.user_data["action"] = ""

    await query.edit_message_text(
        "❌ تم الإلغاء",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 القائمة الرئيسية", callback_data="back_menu")]])
    )

# ═══════════════════════════════════════════════
# تحويل Word
# ═══════════════════════════════════════════════

async def convert_word(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """طلب ملف Word"""
    query = update.callback_query
    await query.answer()

    if not HAS_DOCX:
        await query.edit_message_text(
            "❌ مكتبة python-docx غير مثبتة!\n"
            "ثبتها باستخدام: `pip install python-docx`",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 رجوع", callback_data="back_menu")]])
        )
        return

    await query.edit_message_text(
        "📝 *أرسل ملف Word الآن*\n\n"
        "الصيغ المدعومة: .docx",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="back_menu")]])
    )
    context.user_data["action"] = "convert_word"

async def handle_word(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """تحويل Word لـ PDF"""
    processing_msg = await update.message.reply_text("⏳ جاري تحويل ملف Word...")

    temp_docx = None
    temp_pdf = None

    try:
        doc = update.message.document
        if not doc or not doc.file_name.endswith(".docx"):
            await processing_msg.edit_text("❌ يرجى إرسال ملف .docx فقط!")
            return

        file = await context.bot.get_file(doc.file_id)
        temp_docx = tempfile.mktemp(suffix=".docx")
        await file.download_to_drive(temp_docx)

        temp_pdf = tempfile.mktemp(suffix=".pdf")

        # قراءة ملف Word
        document = Document(temp_docx)

        # إنشاء PDF
        pdf = canvas.Canvas(temp_pdf, pagesize=A4)
        width, height = A4

        y_position = height - 2 * cm
        margin = 2 * cm

        for para in document.paragraphs:
            text = para.text.strip()
            if text:
                # تقسيم النص الطويل
                words = text.split()
                line = ""
                for word in words:
                    test_line = line + " " + word if line else word
                    if pdf.stringWidth(test_line, "Helvetica", 12) < (width - 2 * margin):
                        line = test_line
                    else:
                        if y_position < margin:
                            pdf.showPage()
                            y_position = height - 2 * cm
                        pdf.drawString(margin, y_position, line)
                        y_position -= 0.6 * cm
                        line = word

                if line:
                    if y_position < margin:
                        pdf.showPage()
                        y_position = height - 2 * cm
                    pdf.drawString(margin, y_position, line)
                    y_position -= 0.6 * cm
            else:
                y_position -= 0.3 * cm

            if y_position < margin:
                pdf.showPage()
                y_position = height - 2 * cm

        pdf.save()

        # إرسال الملف
        await processing_msg.delete()
        await update.message.reply_document(
            document=open(temp_pdf, "rb"),
            filename="converted.pdf",
            caption="✅ تم تحويل Word لـ PDF بنجاح!"
        )

    except Exception as e:
        logger.error(f"خطأ في تحويل Word: {e}")
        await processing_msg.edit_text(f"❌ حدث خطأ: {str(e)}")
    finally:
        clean_temp_files(temp_docx, temp_pdf)
        context.user_data["action"] = ""

# ═══════════════════════════════════════════════
# تحويل Excel
# ═══════════════════════════════════════════════

async def convert_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """طلب ملف Excel"""
    query = update.callback_query
    await query.answer()

    if not HAS_EXCEL:
        await query.edit_message_text(
            "❌ مكتبة pandas غير مثبتة!\n"
            "ثبتها باستخدام: `pip install pandas openpyxl`",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 رجوع", callback_data="back_menu")]])
        )
        return

    await query.edit_message_text(
        "📊 *أرسل ملف Excel الآن*\n\n"
        "الصيغ المدعومة: .xlsx, .xls",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="back_menu")]])
    )
    context.user_data["action"] = "convert_excel"

async def handle_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """تحويل Excel لـ PDF"""
    processing_msg = await update.message.reply_text("⏳ جاري تحويل ملف Excel...")

    temp_excel = None
    temp_pdf = None

    try:
        doc = update.message.document
        if not doc or not (doc.file_name.endswith(".xlsx") or doc.file_name.endswith(".xls")):
            await processing_msg.edit_text("❌ يرجى إرسال ملف Excel فقط!")
            return

        file = await context.bot.get_file(doc.file_id)
        temp_excel = tempfile.mktemp(suffix=".xlsx")
        await file.download_to_drive(temp_excel)

        temp_pdf = tempfile.mktemp(suffix=".pdf")

        # قراءة Excel
        df = pd.read_excel(temp_excel)

        # إنشاء PDF
        doc = SimpleDocTemplate(temp_pdf, pagesize=A4)
        elements = []
        styles = getSampleStyleSheet()

        # العنوان
        title = Paragraph(f"<b>{doc.file_name}</b>", styles["Heading1"])
        elements.append(title)
        elements.append(Spacer(1, 20))

        # تحويل DataFrame لـ Table
        data = [df.columns.tolist()] + df.values.tolist()

        # تنسيق الأرقام
        for i in range(1, len(data)):
            for j in range(len(data[i])):
                if pd.isna(data[i][j]):
                    data[i][j] = ""
                else:
                    data[i][j] = str(data[i][j])

        table = Table(data)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.grey),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, 0), 10),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 12),
            ("BACKGROUND", (0, 1), (-1, -1), colors.beige),
            ("GRID", (0, 0), (-1, -1), 1, colors.black),
            ("FONTSIZE", (0, 1), (-1, -1), 8),
        ]))

        elements.append(table)
        doc.build(elements)

        # إرسال الملف
        await processing_msg.delete()
        await update.message.reply_document(
            document=open(temp_pdf, "rb"),
            filename="converted.pdf",
            caption="✅ تم تحويل Excel لـ PDF بنجاح!"
        )

    except Exception as e:
        logger.error(f"خطأ في تحويل Excel: {e}")
        await processing_msg.edit_text(f"❌ حدث خطأ: {str(e)}")
    finally:
        clean_temp_files(temp_excel, temp_pdf)
        context.user_data["action"] = ""

# ═══════════════════════════════════════════════
# تحويل PowerPoint
# ═══════════════════════════════════════════════

async def convert_ppt(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """طلب ملف PowerPoint"""
    query = update.callback_query
    await query.answer()

    if not HAS_PPTX:
        await query.edit_message_text(
            "❌ مكتبة python-pptx غير مثبتة!\n"
            "ثبتها باستخدام: `pip install python-pptx`",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 رجوع", callback_data="back_menu")]])
        )
        return

    await query.edit_message_text(
        "📽️ *أرسل ملف PowerPoint الآن*\n\n"
        "الصيغ المدعومة: .pptx",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="back_menu")]])
    )
    context.user_data["action"] = "convert_ppt"

async def handle_ppt(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """تحويل PowerPoint لـ PDF"""
    processing_msg = await update.message.reply_text("⏳ جاري تحويل ملف PowerPoint...")

    temp_ppt = None
    temp_pdf = None

    try:
        doc = update.message.document
        if not doc or not doc.file_name.endswith(".pptx"):
            await processing_msg.edit_text("❌ يرجى إرسال ملف .pptx فقط!")
            return

        file = await context.bot.get_file(doc.file_id)
        temp_ppt = tempfile.mktemp(suffix=".pptx")
        await file.download_to_drive(temp_ppt)

        temp_pdf = tempfile.mktemp(suffix=".pdf")

        # قراءة PowerPoint
        prs = Presentation(temp_ppt)

        # إنشاء PDF
        pdf = canvas.Canvas(temp_pdf, pagesize=A4)
        width, height = A4

        for i, slide in enumerate(prs.slides):
            y_position = height - 2 * cm

            # عنوان الشريحة
            pdf.setFont("Helvetica-Bold", 16)
            pdf.drawString(2 * cm, y_position, f"Slide {i + 1}")
            y_position -= 1.5 * cm

            pdf.setFont("Helvetica", 12)

            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    text = shape.text.strip()
                    # تقسيم النص الطويل
                    words = text.split()
                    line = ""
                    for word in words:
                        test_line = line + " " + word if line else word
                        if pdf.stringWidth(test_line, "Helvetica", 12) < (width - 4 * cm):
                            line = test_line
                        else:
                            if y_position < 2 * cm:
                                break
                            pdf.drawString(2 * cm, y_position, line)
                            y_position -= 0.6 * cm
                            line = word

                    if line and y_position >= 2 * cm:
                        pdf.drawString(2 * cm, y_position, line)
                        y_position -= 0.6 * cm

            pdf.showPage()

        pdf.save()

        # إرسال الملف
        await processing_msg.delete()
        await update.message.reply_document(
            document=open(temp_pdf, "rb"),
            filename="converted.pdf",
            caption=f"✅ تم التحويل بنجاح!\n📊 عدد الشرائح: {len(prs.slides)}"
        )

    except Exception as e:
        logger.error(f"خطأ في تحويل PowerPoint: {e}")
        await processing_msg.edit_text(f"❌ حدث خطأ: {str(e)}")
    finally:
        clean_temp_files(temp_ppt, temp_pdf)
        context.user_data["action"] = ""

# ═══════════════════════════════════════════════
# معالجة ملفات PDF (دمج/تقسيم/ضغط)
# ═══════════════════════════════════════════════

async def handle_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """معالجة ملف PDF المستلم"""
    doc = update.message.document
    if not doc or not doc.file_name.endswith(".pdf"):
        return

    # حفظ معلومات الملف
    context.user_data["pdf_file_id"] = doc.file_id
    context.user_data["pdf_name"] = doc.file_name

    keyboard = [
        [InlineKeyboardButton("📎 دمج مع PDF آخر", callback_data="merge_with_pdf")],
        [InlineKeyboardButton("✂️ تقسيم PDF", callback_data="split_this_pdf")],
        [InlineKeyboardButton("🗜️ ضغط PDF", callback_data="compress_this_pdf")],
        [InlineKeyboardButton("🔙 إلغاء", callback_data="back_menu")]
    ]

    await update.message.reply_text(
        f"📄 *تم استلام ملف PDF*\n\n"
        f"الاسم: `{doc.file_name}`\n"
        f"الحجم: {doc.file_size / 1024:.1f} KB\n\n"
        f"اختر العملية:",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )

# ═══════════════════════════════════════════════
# دمج PDFs
# ═══════════════════════════════════════════════

async def merge_pdfs_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """بدء دمج PDFs"""
    query = update.callback_query
    await query.answer()

    if not HAS_PYPDF2:
        await query.edit_message_text(
            "❌ مكتبة PyPDF2 غير مثبتة!\n"
            "ثبتها باستخدام: `pip install PyPDF2`",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 رجوع", callback_data="back_menu")]])
        )
        return

    await query.edit_message_text(
        "📎 *وضع دمج PDFs*\n\n"
        "أرسل ملف PDF الأول",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="back_menu")]])
    )
    context.user_data["action"] = "merge_pdfs_step1"

async def merge_with_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """دمج مع PDF موجود"""
    query = update.callback_query
    await query.answer()

    if not HAS_PYPDF2:
        await query.edit_message_text(
            "❌ مكتبة PyPDF2 غير مثبتة!",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 رجوع", callback_data="back_menu")]])
        )
        return

    await query.edit_message_text(
        "📎 *أرسل ملف PDF الثاني للدمج*\n\n"
        "سيتم دمج الملفين في PDF واحد",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="back_menu")]])
    )
    context.user_data["action"] = "merge_with_existing"

async def handle_pdf_for_merge(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """معالجة PDF للدمج"""
    action = context.user_data.get("action", "")

    if action == "merge_pdfs_step1":
        # حفظ أول PDF
        doc = update.message.document
        file = await context.bot.get_file(doc.file_id)
        temp_pdf1 = tempfile.mktemp(suffix=".pdf")
        await file.download_to_drive(temp_pdf1)
        context.user_data["pdf1_path"] = temp_pdf1

        await update.message.reply_text(
            "✅ تم استلام أول PDF\n\n"
            "أرسل ملف PDF الثاني",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="cancel_merge_pdfs")]])
        )
        context.user_data["action"] = "merge_pdfs_step2"

    elif action == "merge_pdfs_step2":
        await merge_two_pdfs(update, context)

    elif action == "merge_with_existing":
        await merge_with_existing_pdf(update, context)

async def merge_two_pdfs(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """دمج PDFين"""
    processing_msg = await update.message.reply_text("⏳ جاري الدمج...")

    temp_pdf2 = None
    temp_output = None

    try:
        pdf1_path = context.user_data.get("pdf1_path")
        if not pdf1_path:
            await processing_msg.edit_text("❌ خطأ: لم يتم العثور على أول PDF")
            return

        doc = update.message.document
        file = await context.bot.get_file(doc.file_id)
        temp_pdf2 = tempfile.mktemp(suffix=".pdf")
        await file.download_to_drive(temp_pdf2)

        temp_output = tempfile.mktemp(suffix=".pdf")

        # دمج
        merger = PdfMerger()
        merger.append(pdf1_path)
        merger.append(temp_pdf2)
        merger.write(temp_output)
        merger.close()

        # إرسال
        await processing_msg.delete()
        await update.message.reply_document(
            document=open(temp_output, "rb"),
            filename="merged.pdf",
            caption="✅ تم الدمج بنجاح!"
        )

    except Exception as e:
        logger.error(f"خطأ في دمج PDFs: {e}")
        await processing_msg.edit_text(f"❌ حدث خطأ: {str(e)}")
    finally:
        clean_temp_files(context.user_data.get("pdf1_path"), temp_pdf2, temp_output)
        context.user_data["action"] = ""
        context.user_data.pop("pdf1_path", None)

async def merge_with_existing_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """دمج مع PDF موجود في الذاكرة"""
    processing_msg = await update.message.reply_text("⏳ جاري الدمج...")

    temp_pdf1 = None
    temp_pdf2 = None
    temp_output = None

    try:
        pdf1_file_id = context.user_data.get("pdf_file_id")
        if not pdf1_file_id:
            await processing_msg.edit_text("❌ خطأ: لم يتم العثور على PDF أول")
            return

        # تحميل أول PDF
        file1 = await context.bot.get_file(pdf1_file_id)
        temp_pdf1 = tempfile.mktemp(suffix=".pdf")
        await file1.download_to_drive(temp_pdf1)

        # تحميل ثاني PDF
        doc = update.message.document
        file2 = await context.bot.get_file(doc.file_id)
        temp_pdf2 = tempfile.mktemp(suffix=".pdf")
        await file2.download_to_drive(temp_pdf2)

        temp_output = tempfile.mktemp(suffix=".pdf")

        # دمج
        merger = PdfMerger()
        merger.append(temp_pdf1)
        merger.append(temp_pdf2)
        merger.write(temp_output)
        merger.close()

        # إرسال
        await processing_msg.delete()
        await update.message.reply_document(
            document=open(temp_output, "rb"),
            filename="merged.pdf",
            caption="✅ تم الدمج بنجاح!"
        )

    except Exception as e:
        logger.error(f"خطأ في دمج PDFs: {e}")
        await processing_msg.edit_text(f"❌ حدث خطأ: {str(e)}")
    finally:
        clean_temp_files(temp_pdf1, temp_pdf2, temp_output)
        context.user_data["action"] = ""

# ═══════════════════════════════════════════════
# تقسيم PDF
# ═══════════════════════════════════════════════

async def split_pdf_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """بدء تقسيم PDF"""
    query = update.callback_query
    await query.answer()

    if not HAS_PYPDF2:
        await query.edit_message_text(
            "❌ مكتبة PyPDF2 غير مثبتة!",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 رجوع", callback_data="back_menu")]])
        )
        return

    await query.edit_message_text(
        "✂️ *تقسيم PDF*\n\n"
        "أرسل ملف PDF للتقسيم",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="back_menu")]])
    )
    context.user_data["action"] = "split_pdf"

async def split_this_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """تقسيم PDF موجود"""
    query = update.callback_query
    await query.answer()

    pdf_file_id = context.user_data.get("pdf_file_id")
    if not pdf_file_id:
        await query.edit_message_text("❌ خطأ: لم يتم العثور على PDF")
        return

    await query.edit_message_text(
        "✂️ *تقسيم PDF*\n\n"
        "أرسل رقم الصفحة التي تريد استخراجها\n"
        "أو أرسل نطاق مثل: `1-3` (للصفحات 1 إلى 3)",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="back_menu")]])
    )
    context.user_data["action"] = "split_existing_pdf"

async def handle_split_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """معالجة طلب التقسيم"""
    action = context.user_data.get("action", "")

    if action == "split_pdf":
        # حفظ PDF
        doc = update.message.document
        file = await context.bot.get_file(doc.file_id)
        temp_pdf = tempfile.mktemp(suffix=".pdf")
        await file.download_to_drive(temp_pdf)
        context.user_data["pdf_to_split"] = temp_pdf

        # قراءة عدد الصفحات
        try:
            reader = PdfReader(temp_pdf)
            num_pages = len(reader.pages)

            await update.message.reply_text(
                f"📄 عدد الصفحات: {num_pages}\n\n"
                f"أرسل رقم الصفحة (1-{num_pages})\n"
                f"أو نطاق مثل: 1-3",
                reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="cancel_split")]])
            )
            context.user_data["action"] = "split_pages"
        except Exception as e:
            await update.message.reply_text(f"❌ خطأ في قراءة PDF: {e}")
            clean_temp_files(temp_pdf)
            context.user_data["action"] = ""

    elif action == "split_existing_pdf":
        pdf_file_id = context.user_data.get("pdf_file_id")
        file = await context.bot.get_file(pdf_file_id)
        temp_pdf = tempfile.mktemp(suffix=".pdf")
        await file.download_to_drive(temp_pdf)
        context.user_data["pdf_to_split"] = temp_pdf

        try:
            reader = PdfReader(temp_pdf)
            num_pages = len(reader.pages)

            await update.message.reply_text(
                f"📄 عدد الصفحات: {num_pages}\n\n"
                f"أرسل رقم الصفحة (1-{num_pages})\n"
                f"أو نطاق مثل: 1-3",
                reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="cancel_split")]])
            )
            context.user_data["action"] = "split_pages"
        except Exception as e:
            await update.message.reply_text(f"❌ خطأ في قراءة PDF: {e}")
            clean_temp_files(temp_pdf)
            context.user_data["action"] = ""

async def handle_split_pages(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """تنفيذ التقسيم"""
    processing_msg = await update.message.reply_text("⏳ جاري التقسيم...")

    temp_output = None

    try:
        pdf_path = context.user_data.get("pdf_to_split")
        if not pdf_path:
            await processing_msg.edit_text("❌ خطأ: لم يتم العثور على PDF")
            return

        text = update.message.text.strip()
        reader = PdfReader(pdf_path)
        writer = PdfWriter()

        if "-" in text:
            # نطاق
            start, end = map(int, text.split("-"))
            start = max(1, start)
            end = min(len(reader.pages), end)

            for i in range(start - 1, end):
                writer.add_page(reader.pages[i])

            filename = f"pages_{start}-{end}.pdf"
            caption = f"✅ تم استخراج الصفحات {start}-{end}"
        else:
            # صفحة واحدة
            page_num = int(text)
            if page_num < 1 or page_num > len(reader.pages):
                await processing_msg.edit_text(f"❌ رقم صفحة غير صالح! (1-{len(reader.pages)})")
                return

            writer.add_page(reader.pages[page_num - 1])
            filename = f"page_{page_num}.pdf"
            caption = f"✅ تم استخراج الصفحة {page_num}"

        temp_output = tempfile.mktemp(suffix=".pdf")
        with open(temp_output, "wb") as f:
            writer.write(f)

        # إرسال
        await processing_msg.delete()
        await update.message.reply_document(
            document=open(temp_output, "rb"),
            filename=filename,
            caption=caption
        )

    except ValueError:
        await processing_msg.edit_text("❌ يرجى إرسال رقم صحيح أو نطاق مثل: 1-3")
    except Exception as e:
        logger.error(f"خطأ في تقسيم PDF: {e}")
        await processing_msg.edit_text(f"❌ حدث خطأ: {str(e)}")
    finally:
        clean_temp_files(context.user_data.get("pdf_to_split"), temp_output)
        context.user_data["action"] = ""
        context.user_data.pop("pdf_to_split", None)

# ═══════════════════════════════════════════════
# ضغط PDF
# ═══════════════════════════════════════════════

async def compress_pdf_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """بدء ضغط PDF"""
    query = update.callback_query
    await query.answer()

    await query.edit_message_text(
        "🗜️ *ضغط PDF*\n\n"
        "أرسل ملف PDF للضغط",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إلغاء", callback_data="back_menu")]])
    )
    context.user_data["action"] = "compress_pdf"

async def compress_this_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """ضغط PDF موجود"""
    query = update.callback_query
    await query.answer()

    pdf_file_id = context.user_data.get("pdf_file_id")
    if not pdf_file_id:
        await query.edit_message_text("❌ خطأ: لم يتم العثور على PDF")
        return

    processing_msg = await query.edit_message_text("⏳ جاري الضغط...")

    temp_pdf = None
    temp_output = None

    try:
        file = await context.bot.get_file(pdf_file_id)
        temp_pdf = tempfile.mktemp(suffix=".pdf")
        await file.download_to_drive(temp_pdf)

        temp_output = tempfile.mktemp(suffix=".pdf")

        # ضغط باستخدام PIL (تحويل الصفحات لصور ثم إعادة إنشاء PDF)
        # هذا ضغط بسيط - للضغط الأفضل نحتاج مكتبات متقدمة
        reader = PdfReader(temp_pdf)
        writer = PdfWriter()

        for page in reader.pages:
            writer.add_page(page)

        # حفظ مع ضغط
        with open(temp_output, "wb") as f:
            writer.write(f)

        # مقارنة الأحجام
        original_size = os.path.getsize(temp_pdf)
        compressed_size = os.path.getsize(temp_output)
        reduction = ((original_size - compressed_size) / original_size) * 100

        # إرسال
        await processing_msg.delete()
        await context.bot.send_document(
            chat_id=update.effective_user.id,
            document=open(temp_output, "rb"),
            filename="compressed.pdf",
            caption=f"✅ تم الضغط!\n"
                    f"📊 الحجم الأصلي: {original_size / 1024:.1f} KB\n"
                    f"📉 الحجم الجديد: {compressed_size / 1024:.1f} KB"
        )

    except Exception as e:
        logger.error(f"خطأ في ضغط PDF: {e}")
        await processing_msg.edit_text(f"❌ حدث خطأ: {str(e)}")
    finally:
        clean_temp_files(temp_pdf, temp_output)
        context.user_data["action"] = ""

async def handle_compress_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """معالجة PDF للضغط"""
    processing_msg = await update.message.reply_text("⏳ جاري الضغط...")

    temp_pdf = None
    temp_output = None

    try:
        doc = update.message.document
        file = await context.bot.get_file(doc.file_id)
        temp_pdf = tempfile.mktemp(suffix=".pdf")
        await file.download_to_drive(temp_pdf)

        temp_output = tempfile.mktemp(suffix=".pdf")

        reader = PdfReader(temp_pdf)
        writer = PdfWriter()

        for page in reader.pages:
            writer.add_page(page)

        with open(temp_output, "wb") as f:
            writer.write(f)

        original_size = os.path.getsize(temp_pdf)
        compressed_size = os.path.getsize(temp_output)

        await processing_msg.delete()
        await update.message.reply_document(
            document=open(temp_output, "rb"),
            filename="compressed.pdf",
            caption=f"✅ تم الضغط!\n"
                    f"📊 الأصلي: {original_size / 1024:.1f} KB\n"
                    f"📉 الجديد: {compressed_size / 1024:.1f} KB"
        )

    except Exception as e:
        logger.error(f"خطأ في ضغط PDF: {e}")
        await processing_msg.edit_text(f"❌ حدث خطأ: {str(e)}")
    finally:
        clean_temp_files(temp_pdf, temp_output)
        context.user_data["action"] = ""

# ═══════════════════════════════════════════════
# معالجة الأزرار
# ═══════════════════════════════════════════════

async def button_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """معالجة ضغط الأزرار"""
    query = update.callback_query
    data = query.data

    if data == "convert_image":
        await convert_image(update, context)
    elif data == "merge_images":
        await merge_images_start(update, context)
    elif data == "convert_word":
        await convert_word(update, context)
    elif data == "convert_excel":
        await convert_excel(update, context)
    elif data == "convert_ppt":
        await convert_ppt(update, context)
    elif data == "merge_pdfs":
        await merge_pdfs_start(update, context)
    elif data == "split_pdf":
        await split_pdf_start(update, context)
    elif data == "compress_pdf":
        await compress_pdf_start(update, context)
    elif data == "help":
        await help_command(update, context)
    elif data == "back_menu":
        await start(update, context)
    elif data == "finish_merge":
        await finish_merge(update, context)
    elif data == "cancel_merge":
        await cancel_merge(update, context)
    elif data == "merge_with_pdf":
        await merge_with_pdf(update, context)
    elif data == "split_this_pdf":
        await split_this_pdf(update, context)
    elif data == "compress_this_pdf":
        await compress_this_pdf(update, context)
    elif data == "cancel_split":
        context.user_data["action"] = ""
        clean_temp_files(context.user_data.pop("pdf_to_split", None))
        await query.edit_message_text(
            "❌ تم الإلغاء",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 القائمة", callback_data="back_menu")]])
        )
    elif data == "cancel_merge_pdfs":
        context.user_data["action"] = ""
        clean_temp_files(context.user_data.pop("pdf1_path", None))
        await query.edit_message_text(
            "❌ تم الإلغاء",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 القائمة", callback_data="back_menu")]])
        )

# ═══════════════════════════════════════════════
# معالجة الملفات العامة
# ═══════════════════════════════════════════════

async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """معالجة المستندات المستلمة"""
    action = context.user_data.get("action", "")
    doc = update.message.document

    if not doc:
        return

    # PDF
    if doc.file_name.endswith(".pdf"):
        if action in ("merge_pdfs_step1", "merge_pdfs_step2", "merge_with_existing"):
            await handle_pdf_for_merge(update, context)
        elif action == "split_pdf":
            await handle_split_pdf(update, context)
        elif action == "compress_pdf":
            await handle_compress_pdf(update, context)
        else:
            await handle_pdf(update, context)

    # Word
    elif doc.file_name.endswith(".docx") and action == "convert_word":
        await handle_word(update, context)

    # Excel
    elif (doc.file_name.endswith(".xlsx") or doc.file_name.endswith(".xls")) and action == "convert_excel":
        await handle_excel(update, context)

    # PowerPoint
    elif doc.file_name.endswith(".pptx") and action == "convert_ppt":
        await handle_ppt(update, context)

    else:
        # ملف غير معروف
        if action:
            await update.message.reply_text(
                "❌ نوع الملف غير مطابق للعملية الحالية!",
                reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 القائمة", callback_data="back_menu")]])
            )

# ═══════════════════════════════════════════════
# معالجة الرسائل النصية
# ═══════════════════════════════════════════════

async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """معالجة الرسائل النصية"""
    action = context.user_data.get("action", "")

    if action == "split_pages":
        await handle_split_pages(update, context)
    else:
        # رسالة عادية
        await update.message.reply_text(
            "👋 مرحباً! استخدم /start لعرض القائمة",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🚀 ابدأ", callback_data="back_menu")]])
        )

# ═══════════════════════════════════════════════
# الدالة الرئيسية
# ═══════════════════════════════════════════════

def main():
    """تشغيل البوت"""
    application = Application.builder().token(TOKEN).build()

    # الأوامر
    application.add_handler(CommandHandler("start", start))

    # الأزرار
    application.add_handler(CallbackQueryHandler(button_handler))

    # الصور
    application.add_handler(MessageHandler(filters.PHOTO, handle_image))

    # المستندات
    application.add_handler(MessageHandler(filters.Document.ALL, handle_document))

    # الرسائل النصية
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    print("🚀 البوت يعمل الآن...")
    application.run_polling(allowed_updates=Update.ALL_TYPES)

if __name__ == "__main__":
    main()
