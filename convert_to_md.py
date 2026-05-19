#!/usr/bin/env python3
"""
═══════════════════════════════════════════════════════════════════════════
  📝 BATCH MARKDOWN CONVERTER
═══════════════════════════════════════════════════════════════════════════

Конвертирует документы в Markdown для удобной работы с AI-ассистентами.

Использование:
    python convert_to_md.py                      # конвертация текущей папки
    python convert_to_md.py --recursive          # рекурсивно
    python convert_to_md.py -d /path/to/docs     # указать папку
    python convert_to_md.py --out markdown       # папка результатов

Поддерживаемые форматы:
    • .docx, .doc       — Word документы
    • .pptx, .ppt       — PowerPoint презентации
    • .xlsx, .xls, .csv — Excel таблицы
    • .pdf              — PDF документы
    • .rtf              — Rich Text Format
    • .odt, .odp, .ods  — LibreOffice форматы
    • .html, .htm       — веб-страницы
    • .epub             — электронные книги
    • .txt              — текстовые файлы

Требования:
    pip install python-docx python-pptx openpyxl PyPDF2 beautifulsoup4 ebooklib
═══════════════════════════════════════════════════════════════════════════
"""

import argparse
import sys
import time
import csv
import re
from pathlib import Path
from io import StringIO



# =============================================================================
# КОНФИГУРАЦИЯ
# =============================================================================

SUPPORTED_FORMATS = {
    "word": {".docx", ".doc"},
    "powerpoint": {".pptx", ".ppt"},
    "excel": {".xlsx", ".xls", ".xlsm", ".csv", ".ods"},
    "pdf": {".pdf"},
    "text": {".txt", ".rtf"},
    "web": {".html", ".htm"},
    "ebook": {".epub"},
    "libreoffice_doc": {".odt", ".fodt"},
    "libreoffice_pres": {".odp", ".fodp"},
}

ALL_FORMATS = set()
for fmts in SUPPORTED_FORMATS.values():
    ALL_FORMATS.update(fmts)

OUTPUT_DIR_NAME = "markdown"



# =============================================================================
# ЦВЕТА КОНСОЛИ
# =============================================================================

class C:
    R = "\033[0m"; B = "\033[1m"; DIM = "\033[2m"
    RED = "\033[91m"; GRN = "\033[92m"; YEL = "\033[93m"
    BLU = "\033[94m"; MAG = "\033[95m"; CYA = "\033[96m"


def init_console():
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.kernel32.SetConsoleMode(
                ctypes.windll.kernel32.GetStdHandle(-11), 7)
        except Exception:
            for attr in dir(C):
                if not attr.startswith("_") and attr.isupper():
                    setattr(C, attr, "")



# =============================================================================
# КОНВЕРТЕРЫ
# =============================================================================

def convert_docx(src: Path) -> str:
    """Конвертирует .docx в Markdown."""
    try:
        from docx import Document
    except ImportError:
        raise ImportError("pip install python-docx")

    doc = Document(str(src))
    lines = []

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            lines.append("")
            continue

        style = para.style.name.lower() if para.style else ""

        if "heading 1" in style:
            lines.append(f"# {text}")
        elif "heading 2" in style:
            lines.append(f"## {text}")
        elif "heading 3" in style:
            lines.append(f"### {text}")
        elif "heading 4" in style:
            lines.append(f"#### {text}")
        elif "heading 5" in style:
            lines.append(f"##### {text}")
        elif "heading" in style:
            lines.append(f"###### {text}")
        elif "list" in style or "bullet" in style:
            lines.append(f"- {text}")
        elif "title" in style:
            lines.append(f"# {text}")
        elif "subtitle" in style:
            lines.append(f"## {text}")
        else:
            lines.append(text)

    # Конвертируем таблицы
    for table in doc.tables:
        lines.append("")
        for i, row in enumerate(table.rows):
            cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
            lines.append("| " + " | ".join(cells) + " |")
            if i == 0:
                lines.append("| " + " | ".join(["---"] * len(cells)) + " |")
        lines.append("")

    return "\n".join(lines)



def convert_pptx(src: Path) -> str:
    """Конвертирует .pptx в Markdown."""
    try:
        from pptx import Presentation
    except ImportError:
        raise ImportError("pip install python-pptx")

    prs = Presentation(str(src))
    lines = []

    for slide_num, slide in enumerate(prs.slides, 1):
        lines.append(f"---\n## Слайд {slide_num}\n")

        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    text = para.text.strip()
                    if not text:
                        continue
                    # Первый текст на слайде — обычно заголовок
                    if shape == slide.shapes[0] and para == shape.text_frame.paragraphs[0]:
                        lines.append(f"### {text}")
                    elif para.level > 0:
                        indent = "  " * para.level
                        lines.append(f"{indent}- {text}")
                    else:
                        lines.append(text)

            if shape.has_table:
                table = shape.table
                lines.append("")
                for i, row in enumerate(table.rows):
                    cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
                    lines.append("| " + " | ".join(cells) + " |")
                    if i == 0:
                        lines.append("| " + " | ".join(["---"] * len(cells)) + " |")
                lines.append("")

        lines.append("")

    return "\n".join(lines)



def convert_xlsx(src: Path) -> str:
    """Конвертирует .xlsx/.xls в Markdown таблицы."""
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise ImportError("pip install openpyxl")

    wb = load_workbook(str(src), data_only=True)
    lines = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        lines.append(f"## Лист: {sheet_name}\n")

        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            lines.append("*(пустой лист)*\n")
            continue

        # Убираем полностью пустые строки в конце
        while rows and all(cell is None for cell in rows[-1]):
            rows.pop()

        if not rows:
            lines.append("*(пустой лист)*\n")
            continue

        # Определяем макс. количество колонок
        max_cols = max(len(row) for row in rows)

        for i, row in enumerate(rows):
            cells = []
            for j in range(max_cols):
                val = row[j] if j < len(row) else None
                cells.append(str(val).strip() if val is not None else "")
            lines.append("| " + " | ".join(cells) + " |")
            if i == 0:
                lines.append("| " + " | ".join(["---"] * max_cols) + " |")

        lines.append("")

    return "\n".join(lines)


def convert_csv_file(src: Path) -> str:
    """Конвертирует .csv в Markdown таблицу."""
    lines = []
    with open(src, "r", encoding="utf-8", errors="replace") as f:
        reader = csv.reader(f)
        rows = list(reader)

    if not rows:
        return "*(пустой файл)*"

    max_cols = max(len(row) for row in rows)

    for i, row in enumerate(rows):
        cells = row + [""] * (max_cols - len(row))
        lines.append("| " + " | ".join(cells) + " |")
        if i == 0:
            lines.append("| " + " | ".join(["---"] * max_cols) + " |")

    return "\n".join(lines)



def convert_pdf(src: Path) -> str:
    """Конвертирует .pdf в Markdown (извлекает текст)."""
    # Пробуем PyPDF2 (новая версия — pypdf)
    try:
        try:
            from pypdf import PdfReader
        except ImportError:
            from PyPDF2 import PdfReader
    except ImportError:
        raise ImportError("pip install pypdf  (или pip install PyPDF2)")

    reader = PdfReader(str(src))
    lines = []

    lines.append(f"# {src.stem}\n")

    for page_num, page in enumerate(reader.pages, 1):
        text = page.extract_text()
        if text and text.strip():
            lines.append(f"## Страница {page_num}\n")
            # Очищаем текст
            cleaned = text.strip()
            # Убираем множественные пробелы
            cleaned = re.sub(r' {2,}', ' ', cleaned)
            lines.append(cleaned)
            lines.append("")

    if len(lines) <= 2:
        lines.append("*(PDF не содержит извлекаемого текста — возможно, это скан)*")

    return "\n".join(lines)


def convert_html(src: Path) -> str:
    """Конвертирует .html в Markdown."""
    try:
        from bs4 import BeautifulSoup
    except ImportError:
        raise ImportError("pip install beautifulsoup4")

    with open(src, "r", encoding="utf-8", errors="replace") as f:
        soup = BeautifulSoup(f.read(), "html.parser")

    # Удаляем скрипты и стили
    for tag in soup(["script", "style", "meta", "link"]):
        tag.decompose()

    lines = []

    # Заголовок
    title = soup.find("title")
    if title and title.text.strip():
        lines.append(f"# {title.text.strip()}\n")

    # Простая конвертация HTML → текст с базовой Markdown-разметкой
    for elem in soup.find_all(["h1", "h2", "h3", "h4", "h5", "h6",
                                "p", "li", "tr", "blockquote", "pre"]):
        text = elem.get_text(strip=True)
        if not text:
            continue

        tag = elem.name
        if tag == "h1":
            lines.append(f"# {text}")
        elif tag == "h2":
            lines.append(f"## {text}")
        elif tag == "h3":
            lines.append(f"### {text}")
        elif tag == "h4":
            lines.append(f"#### {text}")
        elif tag in ("h5", "h6"):
            lines.append(f"##### {text}")
        elif tag == "li":
            lines.append(f"- {text}")
        elif tag == "blockquote":
            lines.append(f"> {text}")
        elif tag == "pre":
            lines.append(f"```\n{elem.get_text()}\n```")
        else:
            lines.append(text)
        lines.append("")

    return "\n".join(lines) if lines else soup.get_text()



def convert_epub(src: Path) -> str:
    """Конвертирует .epub в Markdown."""
    try:
        import ebooklib
        from ebooklib import epub
        from bs4 import BeautifulSoup
    except ImportError:
        raise ImportError("pip install ebooklib beautifulsoup4")

    book = epub.read_epub(str(src))
    lines = []

    # Заголовок книги
    title = book.get_metadata("DC", "title")
    if title:
        lines.append(f"# {title[0][0]}\n")

    for item in book.get_items_of_type(ebooklib.ITEM_DOCUMENT):
        soup = BeautifulSoup(item.get_content(), "html.parser")
        text = soup.get_text(separator="\n").strip()
        if text:
            lines.append(text)
            lines.append("\n---\n")

    return "\n".join(lines)


def convert_txt(src: Path) -> str:
    """Конвертирует .txt/.rtf в Markdown (простое копирование текста)."""
    with open(src, "r", encoding="utf-8", errors="replace") as f:
        content = f.read()
    return content


def convert_odt(src: Path) -> str:
    """Конвертирует .odt через python-docx (или просто извлекает текст)."""
    # Пробуем через odfpy
    try:
        from odf import text as odf_text
        from odf.opendocument import load
        doc = load(str(src))
        lines = []
        for para in doc.getElementsByType(odf_text.P):
            t = ""
            for node in para.childNodes:
                if hasattr(node, "data"):
                    t += node.data
                elif hasattr(node, "__str__"):
                    t += str(node)
            if t.strip():
                lines.append(t.strip())
        return "\n\n".join(lines)
    except ImportError:
        pass

    # Fallback: распаковываем как ZIP и извлекаем content.xml
    try:
        import zipfile
        from xml.etree import ElementTree as ET
        with zipfile.ZipFile(str(src)) as zf:
            with zf.open("content.xml") as f:
                tree = ET.parse(f)
        root = tree.getroot()
        # Собираем весь текст
        texts = []
        for elem in root.iter():
            if elem.text:
                texts.append(elem.text.strip())
            if elem.tail:
                texts.append(elem.tail.strip())
        return "\n".join(t for t in texts if t)
    except Exception as e:
        raise RuntimeError(f"Не удалось прочитать ODT: {e}. pip install odfpy")



# =============================================================================
# МАРШРУТИЗАЦИЯ КОНВЕРТЕРОВ
# =============================================================================

def get_converter(src: Path):
    """Возвращает функцию-конвертер для файла."""
    ext = src.suffix.lower()

    if ext in (".docx", ".doc"):
        return convert_docx
    elif ext in (".pptx", ".ppt"):
        return convert_pptx
    elif ext in (".xlsx", ".xls", ".xlsm"):
        return convert_xlsx
    elif ext == ".csv":
        return convert_csv_file
    elif ext == ".pdf":
        return convert_pdf
    elif ext in (".html", ".htm"):
        return convert_html
    elif ext == ".epub":
        return convert_epub
    elif ext in (".txt", ".rtf"):
        return convert_txt
    elif ext in (".odt", ".fodt"):
        return convert_odt
    elif ext in (".odp", ".fodp"):
        # Для ODP используем fallback через ZIP
        return convert_odt
    elif ext == ".ods":
        return convert_xlsx  # openpyxl не поддерживает ods, будет ошибка
    else:
        return None


# =============================================================================
# СБОР ФАЙЛОВ
# =============================================================================

def collect_files(directory: Path, recursive: bool, exclude_dir: Path):
    """Собирает все поддерживаемые файлы."""
    pattern = "**/*" if recursive else "*"
    files = []
    for path in directory.glob(pattern):
        if not path.is_file():
            continue
        if path.suffix.lower() not in ALL_FORMATS:
            continue
        # Исключаем выходную директорию
        try:
            path.relative_to(exclude_dir)
            continue
        except ValueError:
            pass
        # Исключаем временные файлы
        if path.name.startswith("~$"):
            continue
        # Исключаем сам скрипт
        if path.name == Path(__file__).name:
            continue
        files.append(path)
    return sorted(files, key=lambda p: (p.parent, p.name.lower()))



# =============================================================================
# УТИЛИТЫ
# =============================================================================

def fmt_size(b):
    if b < 1024:
        return f"{b} B"
    if b < 1024 * 1024:
        return f"{b/1024:.1f} KB"
    return f"{b/(1024*1024):.1f} MB"


def fmt_time(s):
    if s < 1:
        return f"{s*1000:.0f} ms"
    if s < 60:
        return f"{s:.1f} s"
    return f"{int(s//60)} мин {s%60:.0f} с"


def sanitize_markdown(text: str) -> str:
    """Очищает Markdown от артефактов."""
    # Убираем множественные пустые строки (оставляем максимум 2)
    text = re.sub(r'\n{4,}', '\n\n\n', text)
    # Убираем trailing whitespace
    lines = [line.rstrip() for line in text.split('\n')]
    return '\n'.join(lines)



# =============================================================================
# MAIN
# =============================================================================

def main():
    init_console()

    parser = argparse.ArgumentParser(
        description="Пакетная конвертация документов в Markdown",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("-d", "--directory", default=".",
                        help="Рабочая директория (по умолчанию: текущая)")
    parser.add_argument("-r", "--recursive", action="store_true",
                        help="Рекурсивный поиск файлов")
    parser.add_argument("-o", "--overwrite", action="store_true",
                        help="Перезаписывать существующие файлы")
    parser.add_argument("--out", default=OUTPUT_DIR_NAME,
                        help=f"Папка для результатов (по умолчанию: {OUTPUT_DIR_NAME})")
    parser.add_argument("--single-file", action="store_true",
                        help="Объединить все в один файл combined.md")
    args = parser.parse_args()

    work_dir = Path(args.directory).resolve()
    if not work_dir.is_dir():
        print(f"{C.RED}❌ Папка не найдена: {work_dir}{C.R}")
        sys.exit(1)

    out_dir = work_dir / args.out
    out_dir.mkdir(exist_ok=True)

    print()
    print(f"{C.B}{C.CYA}╔══════════════════════════════════════════════════════════╗{C.R}")
    print(f"{C.B}{C.CYA}║       📝  BATCH MARKDOWN CONVERTER                      ║{C.R}")
    print(f"{C.B}{C.CYA}╚══════════════════════════════════════════════════════════╝{C.R}\n")
    print(f"  📁 Папка:        {C.B}{work_dir}{C.R}")
    print(f"  📂 Результаты:   {C.B}{out_dir}{C.R}")
    print(f"  🔄 Рекурсивно:   {C.B}{'да' if args.recursive else 'нет'}{C.R}")
    print(f"  ♻️  Перезапись:   {C.B}{'да' if args.overwrite else 'нет'}{C.R}")
    if args.single_file:
        print(f"  📋 Один файл:    {C.B}да (combined.md){C.R}")
    print()

    files = collect_files(work_dir, args.recursive, out_dir)
    if not files:
        print(f"{C.YEL}⚠  Нет файлов для обработки{C.R}")
        sys.exit(0)

    print(f"{C.B}📊 Найдено файлов: {len(files)}{C.R}")
    # Подсчёт по типам
    type_counts = {}
    for f in files:
        ext = f.suffix.lower()
        type_counts[ext] = type_counts.get(ext, 0) + 1
    for ext, count in sorted(type_counts.items()):
        print(f"   • {ext}: {count}")
    print()


    # Проверяем зависимости
    missing = []
    test_imports = {
        "python-docx": "docx",
        "python-pptx": "pptx",
        "openpyxl": "openpyxl",
        "pypdf": "pypdf",
        "beautifulsoup4": "bs4",
    }
    for pkg, module in test_imports.items():
        try:
            __import__(module)
        except ImportError:
            missing.append(pkg)

    if missing:
        print(f"{C.YEL}⚠  Некоторые библиотеки не установлены:{C.R}")
        print(f"   pip install {' '.join(missing)}")
        print(f"   {C.DIM}(файлы, требующие их, будут пропущены){C.R}\n")

    # Конвертация
    stats = {"ok": 0, "skipped": 0, "failed": 0}
    failed_files = []
    combined_content = []
    t_start = time.time()

    for idx, src in enumerate(files, 1):
        rel = src.relative_to(work_dir)
        size = fmt_size(src.stat().st_size)
        target_path = out_dir / (src.stem + ".md")

        prefix = f"  {C.DIM}[{idx:>3}/{len(files)}]{C.R}"

        # Проверяем существование
        if target_path.exists() and not args.overwrite:
            print(f"{prefix} {C.YEL}⊘{C.R}  {rel} {C.DIM}({size}) → уже есть{C.R}")
            stats["skipped"] += 1
            continue

        converter = get_converter(src)
        if not converter:
            print(f"{prefix} {C.YEL}?{C.R}  {rel} {C.DIM}(формат не поддерживается){C.R}")
            stats["skipped"] += 1
            continue

        print(f"{prefix} 📝  {rel} {C.DIM}({size}){C.R}", end="", flush=True)

        t0 = time.time()
        try:
            md_content = converter(src)
            md_content = sanitize_markdown(md_content)

            # Добавляем метаданные в начало файла
            header = f"<!-- Источник: {rel} -->\n"
            header += f"<!-- Конвертировано: {time.strftime('%Y-%m-%d %H:%M')} -->\n\n"
            full_content = header + md_content

            # Записываем файл
            target_path.write_text(full_content, encoding="utf-8")

            # Для combined mode
            if args.single_file:
                combined_content.append(f"# 📄 {rel}\n\n{md_content}\n\n---\n")

            dt = time.time() - t0
            out_size = fmt_size(target_path.stat().st_size)
            print(f" {C.GRN}✓{C.R} {C.DIM}{fmt_time(dt)} → {out_size}{C.R}")
            stats["ok"] += 1

        except ImportError as e:
            print(f" {C.RED}✗ {e}{C.R}")
            stats["failed"] += 1
            failed_files.append((rel, str(e)))
        except Exception as e:
            dt = time.time() - t0
            print(f" {C.RED}✗ {e}{C.R}")
            stats["failed"] += 1
            failed_files.append((rel, str(e)))


    # Объединённый файл
    if args.single_file and combined_content:
        combined_path = out_dir / "combined.md"
        combined_text = "\n".join(combined_content)
        combined_path.write_text(combined_text, encoding="utf-8")
        print(f"\n  📋 Объединённый файл: {C.B}{combined_path}{C.R}")
        print(f"     Размер: {fmt_size(combined_path.stat().st_size)}")

    # Итоги
    total_time = time.time() - t_start

    print()
    print(f"{C.B}{C.CYA}═══════════════════ ИТОГИ ═══════════════════{C.R}")
    print(f"  {C.GRN}✓ Успешно:{C.R}     {stats['ok']}")
    if stats["skipped"]:
        print(f"  {C.YEL}⊘ Пропущено:{C.R}   {stats['skipped']}")
    if stats["failed"]:
        print(f"  {C.RED}✗ Ошибок:{C.R}      {stats['failed']}")
        for f, err in failed_files:
            print(f"      • {f}: {err}")
    print(f"  ⏱  Время:        {fmt_time(total_time)}")
    print(f"  📂 Результаты:   {C.B}{out_dir}{C.R}\n")

    if stats["ok"] > 0:
        print(f"{C.GRN}🎉 Готово!{C.R}")
        print(f"{C.DIM}   💡 Теперь загрузи папку '{args.out}/' в GitHub-репозиторий{C.R}")
        print(f"{C.DIM}   💡 и Kiro сможет идеально прочитать все файлы!{C.R}\n")

    sys.exit(0 if stats["failed"] == 0 else 1)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print(f"\n{C.YEL}⚠  Прервано{C.R}")
        sys.exit(130)
