from __future__ import annotations

import configparser
import logging
import sys
from pathlib import Path
from typing import List, Tuple, Set

from openpyxl import load_workbook

# --- Логирование ---

LOG_FILE = Path("logs") / "audit.log"
LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
logger = logging.getLogger(__name__)

# --- Константы ---

INI_DIR = Path("ini_files")
EXCEL_FILE = Path("list.xlsx")
EXCEL_SHEET = "Лист2"
EXCEL_NAME_COL = "jsonname"
EXCEL_COL_MAILTO = "MailTo"
EXCEL_COL_AUTOPAY = "CBRegGtdAutoGetPay"

# --- Чтение имён файлов из Excel ---

def read_filenames_from_excel(path: Path, sheet_name: str, column_name: str) -> List[Tuple[int, str]]:
    wb = load_workbook(path)
    try:
        ws = wb[sheet_name]

        col_index = None
        for cell in ws[1]:
            if str(cell.value).strip() == column_name:
                col_index = cell.column
                break
        if col_index is None:
            raise ValueError(f"Колонка '{column_name}' не найдена")

        result: List[Tuple[int, str]] = []
        for row in ws.iter_rows(min_row=2, min_col=col_index, max_col=col_index):
            raw = str(row[0].value).strip() if row[0].value else ""
            if not raw:
                continue
            # Берём только имя файла (без каталогов), расширение потом нормализуем
            base = Path(raw).name
            result.append((row[0].row, base))
        return result
    finally:
        wb.close()


# --- Чтение INI ---

def read_ini_fields(path: Path) -> dict[str, str]:
    """
    Возвращает:
      - 'null', если файла нет или нужной секции/ключа нет
      - 'empty', если ключ есть, но значение пустое/пробельное
      - иначе — нормализованное значение
    Никаких исключений наружу не бросает.
    """
    fields = {
        "MailTo": ("MailReg", "MailTo"),
        "CBRegGtdAutoGetPay": ("INV", "CBRegGtdAutoGetPay"),
    }
    result: dict[str, str] = {k: "null" for k in fields}

    if not path.exists():
        logger.warning(f"INI не найден: {path}")
        return result

    encodings_to_try = ("utf-8", "utf-8-sig", "cp1251", "cp866", "latin1")

    # читаем как текст вручную, чтобы контролировать раскодировку
    data: bytes
    try:
        with open(path, "rb") as fb:
            data = fb.read()
    except Exception as e:
        logger.error(f"Не удалось открыть INI {path}: {e}")
        return result

    text: str | None = None
    used_enc: str | None = None
    for enc in encodings_to_try:
        try:
            text = data.decode(enc)
            used_enc = enc
            break
        except UnicodeDecodeError:
            continue

    if text is None:
        logger.error(f"Не удалось декодировать INI {path} ни одной из кодировок {encodings_to_try}")
        return result

    cfg = configparser.ConfigParser(strict=False)  # допускаем дубли ключей
    cfg.optionxform = str  # сохраняем регистр

    try:
        cfg.read_string(text)
    except (configparser.ParsingError, configparser.DuplicateOptionError) as e:
        # Некондиционный INI — просто логируем и возвращаем 'null'
        logger.warning(f"Некорректный INI {path} ({used_enc}): {e}")
        return result
    except Exception as e:
        logger.warning(f"Не удалось распарсить INI {path} ({used_enc}): {e}")
        return result

    # Вынимаем значения
    for out_key, (section, key) in fields.items():
        if not (cfg.has_section(section) and cfg.has_option(section, key)):
            # секции/ключа нет
            result[out_key] = "null"
            continue
        raw = cfg.get(section, key)
        value = raw.strip() if raw is not None else ""
        if not value:
            result[out_key] = "empty"
            continue
        if out_key == "MailTo":
            parts = [p.strip() for p in value.split(",") if p.strip()]
            value = ", ".join(parts) if parts else "empty"
        result[out_key] = value

    return result

# --- Нормализация имён ---

def normalize_name(name: str) -> str:
    return Path(name).stem.lower()

# --- Список ini ---

def list_ini_basenames(ini_dir: Path) -> Set[str]:
    return {p.stem.lower() for p in ini_dir.glob("*.ini")} if ini_dir.exists() else set()

# --- Добавление в Excel ---

def append_missing_ini_rows(
    excel_path: Path,
    sheet_name: str,
    column_name: str,
    existing_names: Set[str],
    ini_dir: Path,
) -> int:
    ini_names = list_ini_basenames(ini_dir)
    to_add = sorted(n for n in ini_names if n not in existing_names)
    if not to_add:
        return 0

    wb = load_workbook(excel_path)
    try:
        ws = wb[sheet_name]
        col_idx = next((cell.column for cell in ws[1] if str(cell.value).strip() == column_name), None)
        if col_idx is None:
            col_idx = ws.max_column + 1
            ws.cell(row=1, column=col_idx, value=column_name)

        last_row = ws.max_row
        for base in to_add:
            last_row += 1
            ws.cell(row=last_row, column=col_idx, value=f"{base}.ini")

        wb.save(excel_path)
        return len(to_add)
    finally:
        wb.close()

# --- Запись результатов ---

def write_results_to_excel(
    excel_path: Path,
    sheet_name: str,
    results: List[Tuple[int, str, str, str]],
) -> None:
    wb = load_workbook(excel_path)
    try:
        ws = wb[sheet_name]

        # гарантируем наличие колонок
        def ensure_col(header: str) -> int:
            idx = next((c.column for c in ws[1] if str(c.value).strip() == header), None)
            if idx is None:
                idx = ws.max_column + 1
                ws.cell(row=1, column=idx, value=header)
            return idx

        col_mail = ensure_col(EXCEL_COL_MAILTO)
        col_auto = ensure_col(EXCEL_COL_AUTOPAY)

        for row_idx, _name, mailto, autoval in results:
            ws.cell(row=row_idx, column=col_mail, value=mailto)
            ws.cell(row=row_idx, column=col_auto, value=autoval)

        wb.save(excel_path)
    finally:
        wb.close()

# --- Main ---

def main() -> int:
    logger.info("Старт приложения")

    if not EXCEL_FILE.exists():
        logger.error(f"Excel не найден: {EXCEL_FILE}")
        return 2

    try:
        filenames = read_filenames_from_excel(EXCEL_FILE, EXCEL_SHEET, EXCEL_NAME_COL)
    except Exception as e:
        logger.exception(f"Ошибка чтения Excel: {e}")
        return 3

    excel_names_norm = {normalize_name(name) for _, name in filenames}
    added = append_missing_ini_rows(EXCEL_FILE, EXCEL_SHEET, EXCEL_NAME_COL, excel_names_norm, INI_DIR)

    if added:
        filenames = read_filenames_from_excel(EXCEL_FILE, EXCEL_SHEET, EXCEL_NAME_COL)

    results: List[Tuple[int, str, str, str]] = []
    for row_idx, name in filenames:
    # гарантированно отбрасываем путь, работаем в INI_DIR
        ini_name = Path(name).name
        ini_path = (INI_DIR / ini_name).with_suffix(".ini")
        try:
            values = read_ini_fields(ini_path)
            results.append((row_idx, name, values["MailTo"], values["CBRegGtdAutoGetPay"]))
        except Exception as e:
            logger.exception(f"Ошибка обработки {ini_path}: {e}")
            results.append((row_idx, name, "null", "null"))


    try:
        write_results_to_excel(EXCEL_FILE, EXCEL_SHEET, results)
    except Exception as e:
        logger.exception(f"Ошибка записи Excel: {e}")
        return 5

    logger.info("Завершение приложения")
    return 0


if __name__ == "__main__":
    sys.exit(main())
