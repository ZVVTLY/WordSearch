#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
WordSearch — поиск ключевого слова во всех файлах указанных директорий.
Оптимизировано для Termux/Android, работает везде.

Поддерживает: текстовые файлы, Excel, PDF, изображения (OCR), архивы.
Параллельная обработка, экспорт в JSON/Excel.
"""

import os
import sys
import argparse
import re
import json
import warnings
import tempfile
import shutil
import hashlib
import time
from pathlib import Path
from typing import List, Set, Tuple, Optional, Dict, Any
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, asdict
from datetime import datetime
import threading

warnings.filterwarnings('ignore')

# ============ ОПЦИОНАЛЬНЫЕ ЗАВИСИМОСТИ ============
OPTIONAL_IMPORTS: Dict[str, bool] = {}

for module in ['openpyxl', 'xlrd', 'PyPDF2', 'pdfplumber', 'PIL', 'pytesseract', 'rarfile']:
    try:
        __import__(module)
        OPTIONAL_IMPORTS[module] = True
    except ImportError:
        OPTIONAL_IMPORTS[module] = False

if OPTIONAL_IMPORTS['openpyxl']:
    import openpyxl
if OPTIONAL_IMPORTS['xlrd']:
    import xlrd
if OPTIONAL_IMPORTS['PyPDF2']:
    import PyPDF2
if OPTIONAL_IMPORTS['pdfplumber']:
    import pdfplumber
if OPTIONAL_IMPORTS['PIL']:
    from PIL import Image
if OPTIONAL_IMPORTS['pytesseract']:
    import pytesseract
if OPTIONAL_IMPORTS['rarfile']:
    import rarfile

import zipfile


# ============ ЦВЕТНОЙ ВЫВОД ============
class Colors:
    RED = '\033[91m'
    GREEN = '\033[92m'
    YELLOW = '\033[93m'
    BLUE = '\033[94m'
    MAGENTA = '\033[95m'
    CYAN = '\033[96m'
    BOLD = '\033[1m'
    END = '\033[0m'

def color(text: str, color_code: str) -> str:
    """Добавляет цвет, если терминал поддерживает."""
    if sys.stdout.isatty():
        return f"{color_code}{text}{Colors.END}"
    return text


@dataclass
class MatchResult:
    line_number: int
    line_text: str
    context: str


@dataclass
class FileResult:
    file_path: str
    file_size: int
    file_type: str
    matches: List[MatchResult]
    scan_time: float


class SecretSearcher:
    DEFAULT_KEYWORD = "секретно"
    
    SKIP_EXTENSIONS = {
        '.exe', '.dll', '.so', '.dylib', '.bin',
        '.mp3', '.mp4', '.avi', '.mov', '.wmv', '.flv', '.mkv',
        '.wav', '.ogg', '.flac', '.aac', '.wma',
    }
    
    IMAGE_EXTENSIONS = {'.jpg', '.jpeg', '.png', '.gif', '.bmp', '.tiff', '.tif', '.webp', '.ico'}
    EXCEL_EXTENSIONS = {'.xlsx', '.xlsm', '.xltx', '.xltm', '.xls', '.xlt'}
    PDF_EXTENSIONS = {'.pdf'}
    ARCHIVE_EXTENSIONS = {'.zip', '.rar', '.7z', '.tar', '.gz', '.bz2', '.xz'}
    OFFICE_EXTENSIONS = {'.docx', '.xlsx', '.pptx', '.odt', '.ods', '.odp'}
    TEXT_EXTENSIONS = {
        '.txt', '.md', '.py', '.js', '.html', '.css', '.xml', '.json',
        '.csv', '.log', '.ini', '.cfg', '.conf', '.yaml', '.yml',
        '.sql', '.sh', '.bat', '.ps1', '.cpp', '.c', '.h', '.java',
        '.rb', '.php', '.go', '.rs', '.ts', '.vue', '.jsx', '.tsx',
        '.rtf', '.doc', '.odt', '.tex', '.csv', '.tsv', '.cfg',
    }
    
    def __init__(
        self,
        directories: List[str],
        keyword: str = None,
        case_sensitive: bool = False,
        extensions: Optional[Set[str]] = None,
        exclude_dirs: Optional[Set[str]] = None,
        max_file_size_mb: float = 100.0,
        show_lines: bool = True,
        context_lines: int = 2,
        enable_ocr: bool = True,
        ocr_lang: str = 'rus+eng',
        search_archives: bool = True,
        max_workers: Optional[int] = None,
        temp_dir: Optional[str] = None,
    ):
        self.directories = self._resolve_directories(directories)
        self.keyword = keyword or self.DEFAULT_KEYWORD
        self.case_sensitive = case_sensitive
        self.extensions = extensions
        self.exclude_dirs = exclude_dirs or {
            '.git', '__pycache__', 'node_modules', '.venv', 'venv',
            '.idea', '.vscode', 'target', 'build', 'dist', '$RECYCLE.BIN',
            'System Volume Information', 'temp', 'tmp',
        }
        self.max_file_size = max_file_size_mb * 1024 * 1024
        self.show_lines = show_lines
        self.context_lines = context_lines
        self.enable_ocr = enable_ocr and OPTIONAL_IMPORTS['pytesseract']
        self.ocr_lang = ocr_lang
        self.search_archives = search_archives
        self.max_workers = max_workers or min(4, (os.cpu_count() or 1))
        self.temp_dir = Path(temp_dir) if temp_dir else Path(tempfile.gettempdir()) / 'secret_search'
        
        flags = 0 if case_sensitive else re.IGNORECASE
        self.pattern = re.compile(re.escape(self.keyword), flags)
        
        self.results: List[FileResult] = []
        self.scanned_files = 0
        self.matched_files = 0
        self.skipped_files = 0
        self.archives_processed = 0
        self.errors: List[Tuple[str, str]] = []
        self.ocr_files = 0
        self.start_time = None
        self._lock = threading.Lock()
    
    def _resolve_directories(self, directories: List[str]) -> List[Path]:
        resolved = []
        for d in directories:
            d = os.path.expanduser(d)
            if len(d) == 2 and d[1] == ':':
                d = d + '\\'
            if sys.platform == 'win32' and len(d) >= 2 and d[1] == ':':
                p = Path(d)
            else:
                p = Path(d).resolve()
            resolved.append(p)
        return resolved
    
    def should_skip_dir(self, dir_path: Path) -> bool:
        name = dir_path.name
        if name in self.exclude_dirs:
            return True
        if name.startswith('$') or name == 'System Volume Information':
            return True
        return False
    
    def _find_matches_in_text(self, text: str) -> List[MatchResult]:
        if not text:
            return []
        lines = text.splitlines()
        matches = []
        for i, line in enumerate(lines, 1):
            if self.pattern.search(line):
                start = max(0, i - self.context_lines - 1)
                end = min(len(lines), i + self.context_lines)
                ctx_lines = lines[start:end]
                context = '\n'.join(f"{j+start+1:4d}: {l}" for j, l in enumerate(ctx_lines))
                matches.append(MatchResult(i, line[:300], context))
        return matches
    
    def read_text_file(self, file_path: Path) -> Optional[str]:
        try:
            size = file_path.stat().st_size
            if size > self.max_file_size:
                with self._lock:
                    self.skipped_files += 1
                return None
            
            encodings = ['utf-8', 'utf-8-sig', 'cp1251', 'koi8-r', 'iso-8859-5', 'latin-1', 'cp866']
            for enc in encodings:
                try:
                    with open(file_path, 'r', encoding=enc, errors='strict') as f:
                        return f.read()
                except (UnicodeDecodeError, UnicodeError):
                    continue
            with open(file_path, 'r', encoding='utf-8', errors='replace') as f:
                return f.read()
        except Exception as e:
            with self._lock:
                self.errors.append((str(file_path), f"Read error: {e}"))
            return None
    
    def read_excel(self, file_path: Path) -> Optional[str]:
        texts = []
        ext = file_path.suffix.lower()
        try:
            if ext in ('.xlsx', '.xlsm', '.xltx', '.xltm'):
                if not OPTIONAL_IMPORTS['openpyxl']:
                    return None
                wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
                for sheet_name in wb.sheetnames:
                    sheet = wb[sheet_name]
                    for row in sheet.iter_rows(values_only=True):
                        for cell in row:
                            if cell is not None:
                                texts.append(str(cell))
                wb.close()
            elif ext in ('.xls', '.xlt'):
                if not OPTIONAL_IMPORTS['xlrd']:
                    return None
                wb = xlrd.open_workbook(file_path, on_demand=True)
                for i in range(wb.nsheets):
                    sheet = wb.sheet_by_index(i)
                    for r in range(sheet.nrows):
                        for c in range(sheet.ncols):
                            val = sheet.cell_value(r, c)
                            if val:
                                texts.append(str(val))
                wb.release_resources()
            return '\n'.join(texts) if texts else None
        except Exception as e:
            with self._lock:
                self.errors.append((str(file_path), f"Excel error: {e}"))
            return None
    
    def read_pdf(self, file_path: Path) -> Optional[str]:
        texts = []
        if OPTIONAL_IMPORTS['pdfplumber']:
            try:
                with pdfplumber.open(file_path) as pdf:
                    for page in pdf.pages:
                        text = page.extract_text()
                        if text:
                            texts.append(text)
                if texts:
                    return '\n'.join(texts)
            except Exception:
                pass
        if OPTIONAL_IMPORTS['PyPDF2']:
            try:
                with open(file_path, 'rb') as f:
                    reader = PyPDF2.PdfReader(f)
                    for page in reader.pages:
                        text = page.extract_text()
                        if text:
                            texts.append(text)
                return '\n'.join(texts) if texts else None
            except Exception as e:
                with self._lock:
                    self.errors.append((str(file_path), f"PDF error: {e}"))
                return None
        return None
    
    def read_image_ocr(self, file_path: Path) -> Optional[str]:
        if not self.enable_ocr:
            return None
        try:
            with self._lock:
                self.ocr_files += 1
            img = Image.open(file_path)
            if img.mode not in ('L', 'RGB'):
                img = img.convert('RGB')
            text = pytesseract.image_to_string(img, lang=self.ocr_lang)
            img.close()
            return text if text.strip() else None
        except Exception as e:
            with self._lock:
                self.errors.append((str(file_path), f"OCR error: {e}"))
            return None
    
    def read_office_xml(self, file_path: Path) -> Optional[str]:
        try:
            texts = []
            with zipfile.ZipFile(file_path, 'r') as zf:
                for name in zf.namelist():
                    if name.endswith(('.xml', '.txt', '.rels')):
                        try:
                            content = zf.read(name).decode('utf-8', errors='ignore')
                            clean = re.sub(r'<[^>]+>', ' ', content)
                            clean = re.sub(r'\s+', ' ', clean).strip()
                            if clean:
                                texts.append(clean)
                        except Exception:
                            pass
            return '\n'.join(texts) if texts else None
        except Exception:
            return None
    
    def _extract_archive(self, archive_path: Path) -> Optional[Path]:
        try:
            ext = archive_path.suffix.lower()
            extract_dir = self.temp_dir / f"extract_{hashlib.md5(str(archive_path).encode()).hexdigest()[:8]}"
            if extract_dir.exists():
                shutil.rmtree(extract_dir)
            extract_dir.mkdir(parents=True, exist_ok=True)
            
            if ext == '.zip' or ext in self.OFFICE_EXTENSIONS:
                with zipfile.ZipFile(archive_path, 'r') as zf:
                    zf.extractall(extract_dir)
            elif ext == '.rar' and OPTIONAL_IMPORTS['rarfile']:
                with rarfile.RarFile(archive_path, 'r') as rf:
                    rf.extractall(extract_dir)
            elif ext in ('.tar', '.gz', '.bz2', '.xz'):
                import tarfile
                with tarfile.open(archive_path, 'r:*') as tf:
                    tf.extractall(extract_dir)
            else:
                return None
            
            with self._lock:
                self.archives_processed += 1
            return extract_dir
        except Exception as e:
            with self._lock:
                self.errors.append((str(archive_path), f"Archive extract error: {e}"))
            return None
    
    def search_archive(self, archive_path: Path) -> List[FileResult]:
        results = []
        extract_dir = self._extract_archive(archive_path)
        if not extract_dir:
            return results
        
        try:
            for root, dirs, files in os.walk(str(extract_dir)):
                root_path = Path(root)
                dirs[:] = [d for d in dirs if not self.should_skip_dir(root_path / d)]
                for filename in files:
                    file_path = root_path / filename
                    inner_result = self._search_single_file(file_path, is_archive_inner=True)
                    if inner_result:
                        rel_path = file_path.relative_to(extract_dir)
                        inner_result.file_path = f"{archive_path}::{rel_path}"
                        results.append(inner_result)
        finally:
            try:
                shutil.rmtree(extract_dir)
            except Exception:
                pass
        return results
    
    def _search_single_file(self, file_path: Path, is_archive_inner: bool = False) -> Optional[FileResult]:
        start_time = time.time()
        ext = file_path.suffix.lower()
        
        if ext in self.SKIP_EXTENSIONS:
            with self._lock:
                self.skipped_files += 1
            return None
        
        if self.extensions is not None and ext not in self.extensions:
            return None
        
        try:
            size = file_path.stat().st_size
            if size > self.max_file_size:
                with self._lock:
                    self.skipped_files += 1
                return None
        except OSError:
            return None
        
        if not is_archive_inner:
            with self._lock:
                self.scanned_files += 1
        
        text = None
        file_type = "text"
        
        if ext in self.TEXT_EXTENSIONS:
            text = self.read_text_file(file_path)
        elif ext in self.EXCEL_EXTENSIONS:
            text = self.read_excel(file_path)
            file_type = "excel"
        elif ext in self.PDF_EXTENSIONS:
            text = self.read_pdf(file_path)
            file_type = "pdf"
        elif ext in self.IMAGE_EXTENSIONS:
            text = self.read_image_ocr(file_path)
            file_type = "image_ocr"
        elif ext in self.OFFICE_EXTENSIONS:
            text = self.read_office_xml(file_path)
            file_type = "office"
        else:
            text = self.read_text_file(file_path)
        
        if text is None:
            return None
        
        matches = self._find_matches_in_text(text)
        if not matches:
            return None
        
        scan_time = time.time() - start_time
        
        return FileResult(
            file_path=str(file_path),
            file_size=size,
            file_type=file_type,
            matches=matches,
            scan_time=scan_time,
        )
    
    def search_file(self, file_path: Path) -> List[FileResult]:
        ext = file_path.suffix.lower()
        if self.search_archives and (ext in self.ARCHIVE_EXTENSIONS or ext in self.OFFICE_EXTENSIONS):
            return self.search_archive(file_path)
        result = self._search_single_file(file_path)
        return [result] if result else []
    
    def _collect_files(self) -> List[Path]:
        all_files = []
        for directory in self.directories:
            if not directory.exists():
                print(color(f"⚠️  Не найдено: {directory}", Colors.YELLOW))
                continue
            try:
                for root, dirs, files in os.walk(str(directory)):
                    root_path = Path(root)
                    dirs[:] = [d for d in dirs if not self.should_skip_dir(root_path / d)]
                    for filename in files:
                        all_files.append(root_path / filename)
            except PermissionError:
                print(color(f"⛔ Нет доступа к: {directory}", Colors.RED))
            except Exception as e:
                print(color(f"❌ Ошибка сканирования {directory}: {e}", Colors.RED))
        return all_files
    
    def run(self) -> None:
        self.start_time = time.time()
        print(color("=" * 70, Colors.CYAN))
        print(color(f"🔍 WordSearch — поиск: '{self.keyword}'", Colors.BOLD + Colors.CYAN))
        print(color(f"📁 Директории: {', '.join(str(d) for d in self.directories)}", Colors.BLUE))
        print(color(f"⚡ Потоков: {self.max_workers}", Colors.BLUE))
        print(color("=" * 70, Colors.CYAN))
        
        all_files = self._collect_files()
        total = len(all_files)
        print(color(f"\n📁 Всего файлов для проверки: {total}", Colors.YELLOW))
        
        if total == 0:
            return
        
        processed = 0
        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            future_to_file = {executor.submit(self.search_file, fp): fp for fp in all_files}
            for future in as_completed(future_to_file):
                processed += 1
                file_path = future_to_file[future]
                
                if processed % 50 == 0 or processed == total:
                    pct = processed * 100 // total
                    bar = "█" * (pct // 5) + "░" * (20 - pct // 5)
                    print(f"\r   [{bar}] {pct}% ({processed}/{total})", end='', flush=True)
                
                try:
                    results = future.result()
                    for result in results:
                        if result:
                            with self._lock:
                                self.matched_files += 1
                            self.results.append(result)
                except Exception as e:
                    with self._lock:
                        self.errors.append((str(file_path), f"Process error: {e}"))
        
        print()
    
    def print_results(self) -> None:
        elapsed = time.time() - self.start_time if self.start_time else 0
        
        print("\n" + color("=" * 75, Colors.GREEN))
        print(color(f"📊 РЕЗУЛЬТАТЫ ПОИСКА: '{self.keyword}'", Colors.BOLD + Colors.GREEN))
        print(color("=" * 75, Colors.GREEN))
        
        if not self.results:
            print(color("\n❌ Совпадений не найдено.", Colors.YELLOW))
        else:
            for result in self.results:
                print(f"\n{color('📄', Colors.CYAN)} {color(result.file_path, Colors.BOLD)} [{result.file_type}] ({result.file_size} bytes)")
                print(color("-" * 60, Colors.BLUE))
                for match in result.matches:
                    highlighted = self.pattern.sub(
                        lambda m: color(m.group(), Colors.RED + Colors.BOLD),
                        match.line_text[:200]
                    )
                    print(f"   {color('Строка', Colors.YELLOW)} {match.line_number}: >>> {highlighted}")
                    if self.context_lines > 0 and match.context:
                        print(f"   {color('Контекст:', Colors.MAGENTA)}\n{match.context}")
        
        print("\n" + color("=" * 75, Colors.GREEN))
        print(color(f"📈 СТАТИСТИКА (за {elapsed:.1f} сек):", Colors.BOLD))
        print(f"   {color('Просканировано файлов:', Colors.CYAN)}    {self.scanned_files}")
        print(f"   {color('Совпадений найдено:', Colors.GREEN)}       {self.matched_files}")
        print(f"   {color('Пропущено:', Colors.YELLOW)}                {self.skipped_files}")
        print(f"   {color('Архивов обработано:', Colors.MAGENTA)}       {self.archives_processed}")
        print(f"   {color('OCR-изображений:', Colors.CYAN)}           {self.ocr_files}")
        print(f"   {color('Ошибок:', Colors.RED)}                     {len(self.errors)}")
        
        print(f"\n{color('📦 МОДУЛИ:', Colors.BOLD)}")
        for name, ok in OPTIONAL_IMPORTS.items():
            status = color("✅", Colors.GREEN) if ok else color("❌", Colors.RED)
            print(f"   {status} {name}")
        print(color("=" * 75, Colors.GREEN))
        
        if self.errors:
            print(f"\n{color('⚠️  ОШИБКИ', Colors.RED)} ({len(self.errors)}):")
            for path, err in self.errors[:10]:
                print(f"   {color(Path(path).name, Colors.YELLOW)}: {err}")
            if len(self.errors) > 10:
                print(f"   {color(f'... и ещё {len(self.errors) - 10}', Colors.YELLOW)}")
    
    def export_json(self, output_path: str) -> None:
        data = {
            "search_params": {
                "keyword": self.keyword,
                "case_sensitive": self.case_sensitive,
                "directories": [str(d) for d in self.directories],
                "scan_date": datetime.now().isoformat(),
            },
            "statistics": {
                "scanned_files": self.scanned_files,
                "matched_files": self.matched_files,
                "skipped_files": self.skipped_files,
                "archives_processed": self.archives_processed,
                "ocr_files": self.ocr_files,
                "errors_count": len(self.errors),
                "scan_time_seconds": round(time.time() - self.start_time, 2) if self.start_time else 0,
            },
            "errors": [{"file": f, "error": e} for f, e in self.errors[:100]],
            "results": []
        }
        for result in self.results:
            result_dict = {
                "file_path": result.file_path,
                "file_size": result.file_size,
                "file_type": result.file_type,
                "scan_time": round(result.scan_time, 3),
                "matches": [
                    {"line_number": m.line_number, "line_text": m.line_text, "context": m.context}
                    for m in result.matches
                ]
            }
            data["results"].append(result_dict)
        
        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        print(color(f"\n💾 JSON сохранён: {output_path}", Colors.GREEN))
    
    def export_excel(self, output_path: str) -> None:
        if not OPTIONAL_IMPORTS['openpyxl']:
            print(color("❌ openpyxl не установлен: pip install openpyxl", Colors.RED))
            return
        
        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "Результаты"
        headers = ["Файл", "Тип", "Размер", "Время", "Строка", "Текст", "Контекст"]
        ws1.append(headers)
        
        for result in self.results:
            for match in result.matches:
                ws1.append([
                    result.file_path,
                    result.file_type,
                    result.file_size,
                    round(result.scan_time, 3),
                    match.line_number,
                    match.line_text,
                    match.context
                ])
        
        for col in ws1.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    max_length = max(max_length, len(str(cell.value)))
                except:
                    pass
            ws1.column_dimensions[column].width = min(max_length + 2, 100)
        
        ws2 = wb.create_sheet("Статистика")
        ws2.append(["Параметр", "Значение"])
        for k, v in [
            ("Ключевое слово", self.keyword),
            ("Регистрозависимый", "Да" if self.case_sensitive else "Нет"),
            ("Директории", ", ".join(str(d) for d in self.directories)),
            ("Дата", datetime.now().isoformat()),
            ("", ""),
            ("Просканировано", self.scanned_files),
            ("Совпадений", self.matched_files),
            ("Пропущено", self.skipped_files),
            ("Архивов", self.archives_processed),
            ("OCR", self.ocr_files),
            ("Ошибок", len(self.errors)),
        ]:
            ws2.append([k, v])
        
        if self.errors:
            ws3 = wb.create_sheet("Ошибки")
            ws3.append(["Файл", "Ошибка"])
            for f, e in self.errors:
                ws3.append([f, e])
        
        wb.save(output_path)
        print(color(f"💾 Excel сохранён: {output_path}", Colors.GREEN))


def create_test_files(directory: str = "./test_data") -> None:
    """Создаёт тестовые файлы для проверки программы."""
    test_dir = Path(directory)
    test_dir.mkdir(exist_ok=True)
    
    # Текстовый файл
    (test_dir / "secret_doc.txt").write_text(
        "Это обычный документ.\n"
        "Здесь написано слово секретно.\n"
        "И ещё одна строка.\n"
        "Вот ещё одно упоминание: секретно!\n"
        "Конец документа.\n",
        encoding='utf-8'
    )
    
    # Markdown файл
    (test_dir / "readme.md").write_text(
        "# Тестовый проект\n\n"
        "## Описание\n\n"
        "Этот файл содержит слово **секретно** для проверки.\n\n"
        "## Детали\n\n"
        "Ничего секретного здесь нет, кроме слова секретно.\n",
        encoding='utf-8'
    )
    
    # Python файл
    (test_dir / "script.py").write_text(
        "#!/usr/bin/env python3\n"
        "# Этот скрипт тестовый\n"
        "password = \"секретно123\"  # секретно!\n"
        "print(\"Hello World\")\n"
        "# Конец\n",
        encoding='utf-8'
    )
    
    # JSON файл
    (test_dir / "config.json").write_text(
        '{\n'
        '  "name": "test",\n'
        '  "level": "секретно",\n'
        '  "value": 42\n'
        '}\n',
        encoding='utf-8'
    )
    
    print(color(f"✅ Тестовые файлы созданы в: {test_dir.absolute()}", Colors.GREEN))
    print(color("   Запусти: python wordsearch.py ./test_data", Colors.CYAN))


def main():
    parser = argparse.ArgumentParser(
        description='WordSearch — поиск слова во всех файлах (Termux/Android compatible)',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
ПРИМЕРЫ:
  # Поиск в текущей директории
  python wordsearch.py .

  # Поиск на Android (внутренняя память)
  python wordsearch.py /sdcard

  # Поиск с экспортом в JSON
  python wordsearch.py ./docs --export-json results.json

  # Поиск с экспортом в Excel
  python wordsearch.py ./docs --export-xlsx report.xlsx

  # Создать тестовые файлы
  python wordsearch.py --create-test

  # Параллельный поиск
  python wordsearch.py ./big_folder -w 4

  # Другое слово
  python wordsearch.py ./docs --keyword "конфиденциально"
        """
    )
    
    parser.add_argument('directories', nargs='*', help='Директории для поиска')
    parser.add_argument('-k', '--keyword', default='секретно', help='Искомое слово')
    parser.add_argument('-c', '--case-sensitive', action='store_true', help='Учитывать регистр')
    parser.add_argument('-e', '--extensions', nargs='+', help='Фильтр по расширениям')
    parser.add_argument('--exclude-dirs', nargs='+', default=None, help='Исключить директории')
    parser.add_argument('--max-size', type=float, default=100.0, help='Макс. размер файла (МБ)')
    parser.add_argument('--no-lines', action='store_true', help='Не показывать строки')
    parser.add_argument('--context', type=int, default=2, help='Строк контекста')
    parser.add_argument('--no-ocr', action='store_true', help='Отключить OCR')
    parser.add_argument('--ocr-lang', default='rus+eng', help='Язык OCR')
    parser.add_argument('--no-archives', action='store_true', help='Не искать в архивах')
    parser.add_argument('-w', '--workers', type=int, default=None, help='Число потоков')
    parser.add_argument('--export-json', help='Экспорт в JSON')
    parser.add_argument('--export-xlsx', help='Экспорт в Excel')
    parser.add_argument('--create-test', action='store_true', help='Создать тестовые файлы')
    
    args = parser.parse_args()
    
    if args.create_test:
        create_test_files()
        return
    
    if not args.directories:
        args.directories = ["."]
    
    extensions = set(args.extensions) if args.extensions else None
    exclude_dirs = set(args.exclude_dirs) if args.exclude_dirs else None
    
    searcher = SecretSearcher(
        directories=args.directories,
        keyword=args.keyword,
        case_sensitive=args.case_sensitive,
        extensions=extensions,
        exclude_dirs=exclude_dirs,
        max_file_size_mb=args.max_size,
        show_lines=not args.no_lines,
        context_lines=args.context,
        enable_ocr=not args.no_ocr,
        ocr_lang=args.ocr_lang,
        search_archives=not args.no_archives,
        max_workers=args.workers,
    )
    
    searcher.run()
    searcher.print_results()
    
    if args.export_json:
        searcher.export_json(args.export_json)
    if args.export_xlsx:
        searcher.export_excel(args.export_xlsx)


if __name__ == "__main__":
    main()
