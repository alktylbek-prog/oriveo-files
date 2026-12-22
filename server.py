import os
import csv
import uuid
import zipfile
from typing import Dict, List, Any
from fastapi import FastAPI
from fastapi.staticfiles import StaticFiles
from mcp.server.fastmcp import FastMCP
from docx import Document
from openpyxl import Workbook
from fpdf import FPDF
from PIL import Image, ImageDraw
import matplotlib

os.makedirs("downloads", exist_ok=True)
mcp = FastMCP("AllInOneFileGenerator", stateless_http=True)

FONT_PATH = os.path.join(os.path.dirname(matplotlib.__file__), "mpl-data", "fonts", "ttf", "DejaVuSans.ttf")

def get_base_url() -> str:
    return os.environ.get("RENDER_EXTERNAL_URL", "http://localhost:8000").rstrip("/")

def _prepare_path(filename: str) -> tuple[str, str]:
    safe_name = os.path.basename(filename)
    folder_id = uuid.uuid4().hex[:8]
    target_dir = os.path.join("downloads", folder_id)
    os.makedirs(target_dir, exist_ok=True)
    return os.path.join(target_dir, safe_name), f"{get_base_url()}/files/{folder_id}/{safe_name}"

@mcp.tool()
def create_text_or_code_file(filename: str, content: str) -> str:
    """Создаёт текстовый файл, код или векторную графику (.txt, .html, .css, .js, .gd, .tscn, .svg, .json, .md, .py)."""
    file_path, url = _prepare_path(filename)
    with open(file_path, "w", encoding="utf-8") as f:
        f.write(content)
    return f"Файл готов: {url}"

@mcp.tool()
def create_csv_file(filename: str, rows: List[List[Any]]) -> str:
    """Создаёт таблицу CSV (.csv) с поддержкой русского языка."""
    if not filename.endswith(".csv"):
        filename += ".csv"
    file_path, url = _prepare_path(filename)
    with open(file_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerows(rows)
    return f"CSV таблица готова: {url}"

@mcp.tool()
def create_word_doc(filename: str, title: str, paragraphs: List[str]) -> str:
    """Создаёт документ Word (.docx) с заголовком и абзацами."""
    if not filename.endswith(".docx"):
        filename += ".docx"
    file_path, url = _prepare_path(filename)
    doc = Document()
    if title:
        doc.add_heading(title, level=1)
    for p in paragraphs:
        doc.add_paragraph(p)
    doc.save(file_path)
    return f"Документ Word готов: {url}"

@mcp.tool()
def create_excel_table(filename: str, rows: List[List[Any]]) -> str:
    """Создаёт таблицу Excel (.xlsx) из списка строк."""
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"
    file_path, url = _prepare_path(filename)
    wb = Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    wb.save(file_path)
    return f"Таблица Excel готова: {url}"

@mcp.tool()
def create_pdf_file(filename: str, text: str) -> str:
    """Создаёт PDF-документ (.pdf) с поддержкой русского языка и латиницы."""
    if not filename.endswith(".pdf"):
        filename += ".pdf"
    file_path, url = _prepare_path(filename)
    pdf = FPDF()
    pdf.add_page()
    if os.path.exists(FONT_PATH):
        pdf.add_font("DejaVu", "", FONT_PATH)
        pdf.set_font("DejaVu", size=12)
    else:
        pdf.set_font("Helvetica", size=12)
    pdf.multi_cell(0, 10, text=text)
    pdf.output(file_path)
    return f"PDF готов: {url}"

@mcp.tool()
def create_image(filename: str, width: int, height: int, bg_color: str = "#3498db", text: str = "") -> str:
    """Создаёт картинку (.png или .jpg) заданного размера, цвета (HEX) и с надписью."""
    if not filename.lower().endswith((".png", ".jpg", ".jpeg")):
        filename += ".png"
    file_path, url = _prepare_path(filename)
    img = Image.new("RGB", (width, height), color=bg_color)
    if text:
        draw = ImageDraw.Draw(img)
        draw.text((width // 10, height // 2), text, fill="white")
    img.save(file_path)
    return f"Картинка готова: {url}"

@mcp.tool()
def create_zip_archive(zip_name: str, files: Dict[str, str]) -> str:
    """Упаковывает словарь {путь_внутри_архива: содержимое} в .zip архив."""
    if not zip_name.endswith(".zip"):
        zip_name += ".zip"
    file_path, url = _prepare_path(zip_name)
    with zipfile.ZipFile(file_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for fname, content in files.items():
            zf.writestr(fname, content)
    return f"Архив готов: {url}"

app = FastAPI()
app.mount("/files", StaticFiles(directory="downloads"), name="files")
app.mount("/", mcp.streamable_http_app())
