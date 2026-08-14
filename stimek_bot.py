#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Stimek Bot - Full version for Railway / Render
Supports: photo (OCR), .docx, .xlsx, .pdf, .txt, text messages
"""

import asyncio
import logging
import os
import re
import tempfile
from urllib.parse import quote

import pandas as pd
from playwright.async_api import async_playwright
from telegram import Update
from telegram.ext import (
    ApplicationBuilder, ContextTypes, MessageHandler,
    CommandHandler, filters,
)

try:
    from paddleocr import PaddleOCR
    OCR_OK = True
except ImportError:
    OCR_OK = False

try:
    from docx import Document
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

try:
    import pdfplumber
    PDF_OK = True
except ImportError:
    PDF_OK = False

try:
    import openpyxl
    XLSX_OK = True
except ImportError:
    XLSX_OK = False

logging.basicConfig(
    format="%(asctime)s | %(levelname)s | %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

_ocr = None
def get_ocr():
    global _ocr
    if _ocr is None and OCR_OK:
        logger.info("Loading PaddleOCR...")
        _ocr = PaddleOCR(use_angle_cls=True, lang="ru", show_log=False, use_gpu=False)
    return _ocr

def clean_line(text):
    text = str(text).strip()
    if len(text) < 3:
        return ""
    text = re.sub(r"^(\d+[.\)\-]?|—|№|\*|\-+)\s*", "", text)
    text = re.sub(r"\s*[(\[]?\d+\s*(шт\.?|шт|штук|шт\.)[)\]]?\s*$", "", text, flags=re.I)
    text = re.sub(r"\s*[(\[]\d+[)\]]\s*$", "", text)
    if re.match(r"^\d+$", text):
        return ""
    return text.strip()

def dedup_keep_order(lines):
    seen = set()
    out = []
    for line in lines:
        key = line.lower()
        if key not in seen:
            seen.add(key)
            out.append(line)
    return out

def extract_image(path):
    ocr = get_ocr()
    if not ocr:
        raise RuntimeError("OCR not available")
    result = ocr.ocr(path, cls=True)
    lines = []
    if result and result[0]:
        for line in result[0]:
            if line:
                c = clean_line(line[1][0])
                if c:
                    lines.append(c)
    return lines

def extract_docx(path):
    if not DOCX_OK:
        raise RuntimeError("python-docx not installed")
    doc = Document(path)
    lines = []
    for para in doc.paragraphs:
        c = clean_line(para.text)
        if c:
            lines.append(c)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                c = clean_line(cell.text)
                if c:
                    lines.append(c)
    return lines

def extract_xlsx(path):
    if not XLSX_OK:
        raise RuntimeError("openpyxl not installed")
    wb = openpyxl.load_workbook(path, data_only=True)
    lines = []
    for sheet in wb.worksheets:
        for row in sheet.iter_rows(values_only=True):
            for cell in row:
                if cell is not None:
                    c = clean_line(str(cell))
                    if c:
                        lines.append(c)
    return lines

def extract_pdf(path):
    if not PDF_OK:
        raise RuntimeError("pdfplumber not installed")
    lines = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                for line in text.split("\n"):
                    c = clean_line(line)
                    if c:
                        lines.append(c)
    return lines

def extract_txt(path):
    lines = []
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        for line in f:
            c = clean_line(line)
            if c:
                lines.append(c)
    return lines

async def safe_text(page, selector):
    try:
        el = await page.query_selector(selector)
        if el:
            return (await el.inner_text()).strip()
    except:
        pass
    return ""

async def search_stimek(page, query, idx):
    url = f"https://stimek.ru/search/?q={quote(query)}"
    try:
        await page.goto(url, wait_until="domcontentloaded")
        await page.wait_for_timeout(3500)

        card_selectors = [
            ".product-item-info-container",
            "[data-entity=\"item\"]",
            ".catalog-item",
            ".product-card",
            ".item",
            ".product-item",
        ]
        card = None
        for sel in card_selectors:
            card = await page.query_selector(sel)
            if card:
                break

        if not card:
            return {
                "№": idx,
                "запрос": query,
                "название": "❌ Не найдено",
                "артикул": "",
                "код_товара": "",
                "цена": "",
                "ссылка": url,
            }

        link_el = await card.query_selector("a")
        href = await link_el.get_attribute("href") if link_el else ""
        product_url = (
            f"https://stimek.ru{href}"
            if href.startswith("/")
            else (href or url)
        )

        await page.goto(product_url, wait_until="domcontentloaded")
        await page.wait_for_timeout(2500)

        title = await safe_text(page, "h1")
        if not title:
            title = await safe_text(page, ".product-title, .detail-title, .title")

        article = await safe_text(
            page,
            ".article-value, .product-article, [itemprop=\"sku\"], .sku, .articul",
        )
        code = await safe_text(
            page,
            ".sku-value, .product-code, .element-code, .code, .item-code",
        )
        price = await safe_text(
            page,
            ".product-price-current, .price-value, .current-price, .price",
        )

        return {
            "№": idx,
            "запрос": query,
            "название": title or "—",
            "артикул": article,
            "код_товара": code,
            "цена": price,
            "ссылка": product_url,
        }
    except Exception as e:
        logger.error(f"Error \"{query}\": {e}")
        return {
            "№": idx,
            "запрос": query,
            "название": f"❌ Ошибка: {str(e)[:60]}",
            "артикул": "",
            "код_товара": "",
            "цена": "",
            "ссылка": url,
        }

async def process_file(file_path, original_name):
    ext = original_name.lower().split(".")[-1]
    logger.info(f"Extracting from {original_name}")

    if ext in ("jpg", "jpeg", "png", "bmp", "webp", "tiff"):
        lines = extract_image(file_path)
    elif ext == "docx":
        lines = extract_docx(file_path)
    elif ext in ("xlsx", "xls"):
        lines = extract_xlsx(file_path)
    elif ext == "pdf":
        lines = extract_pdf(file_path)
    elif ext == "txt":
        lines = extract_txt(file_path)
    else:
        raise ValueError(f"Unsupported format: .{ext}")

    if not lines:
        raise ValueError("No items recognized.")

    lines = dedup_keep_order(lines)
    logger.info(f"Items: {len(lines)}")

    results = []
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page = await browser.new_page()
        page.set_default_timeout(15000)
        for i, query in enumerate(lines, start=1):
            logger.info(f"[{i}/{len(lines)}] {query}")
            results.append(await search_stimek(page, query, i))
            await asyncio.sleep(1.5)
        await browser.close()

    df = pd.DataFrame(results)
    cols = ["№", "запрос", "название", "артикул", "код_товара", "цена", "ссылка"]
    df = df[[c for c in cols if c in df.columns]]
    out_path = file_path + "_result.xlsx"
    df.to_excel(out_path, index=False, engine="openpyxl")
    return out_path

async def cmd_start(update, context):
    await update.message.reply_text(
        "👋 Bot for searching products on *stimek.ru*.\n\n"
        "Send me:\n"
        "• 📷 Photo of handwritten list\n"
        "• 📄 .docx, 📊 .xlsx, 📑 .pdf\n"
        "• ✏️ Text list\n\n"
        "I will return Excel with article numbers in order.",
        parse_mode="Markdown",
    )

async def handle_photo(update, context):
    photo = update.message.photo[-1]
    msg = update.message
    status = await msg.reply_text("⏳ Downloading photo...")
    file = await photo.get_file()
    with tempfile.NamedTemporaryFile(suffix=".jpg", delete=False) as tmp:
        await file.download_to_drive(tmp.name)
        tmp_path = tmp.name
    await status.edit_text("🔍 Recognizing text and searching...")
    try:
        out = await process_file(tmp_path, "photo.jpg")
        await msg.reply_document(document=open(out, "rb"), caption="✅ Done!")
        await status.delete()
    except Exception as e:
        await status.edit_text(f"❌ {e}")
    finally:
        for p in (tmp_path, tmp_path + "_result.xlsx"):
            if os.path.exists(p):
                os.unlink(p)

async def handle_document(update, context):
    doc = update.message.document
    ext = doc.file_name.split(".")[-1] if "." in doc.file_name else "bin"
    msg = update.message
    status = await msg.reply_text("⏳ Downloading file...")
    file = await doc.get_file()
    with tempfile.NamedTemporaryFile(suffix=f".{ext}", delete=False) as tmp:
        await file.download_to_drive(tmp.name)
        tmp_path = tmp.name
    await status.edit_text("🔍 Searching on *stimek.ru*...", parse_mode="Markdown")
    try:
        out = await process_file(tmp_path, f"order.{ext}")
        await msg.reply_document(document=open(out, "rb"), caption="✅ Done!")
        await status.delete()
    except Exception as e:
        await status.edit_text(f"❌ {e}")
    finally:
        for p in (tmp_path, tmp_path + "_result.xlsx"):
            if os.path.exists(p):
                os.unlink(p)

async def handle_text(update, context):
    text = update.message.text
    lines = [clean_line(l) for l in text.split("\n")]
    lines = [l for l in lines if l]
    if not lines:
        await update.message.reply_text("❌ No items found.")
        return
    await update.message.reply_text(
        f"📋 *{len(lines)}* items. Searching...", parse_mode="Markdown"
    )
    with tempfile.NamedTemporaryFile(mode="w", suffix=".txt", delete=False, encoding="utf-8") as f:
        for line in lines:
            f.write(line + "\n")
        tmp = f.name
    try:
        out = await process_file(tmp, "order.txt")
        await update.message.reply_document(document=open(out, "rb"), caption="✅ Done!")
    except Exception as e:
        await update.message.reply_text(f"❌ {e}")
    finally:
        for p in (tmp, tmp + "_result.xlsx"):
            if os.path.exists(p):
                os.unlink(p)

def main():
    TOKEN = os.getenv("BOT_TOKEN", "")
    if not TOKEN:
        print("❌ Set BOT_TOKEN environment variable")
        return
    app = ApplicationBuilder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))
    logger.info("🤖 Bot started")
    app.run_polling()

if __name__ == "__main__":
    main()
