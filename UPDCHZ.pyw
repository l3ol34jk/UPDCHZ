"""Выгрузка маркировки из архивов ZIP и отдельных УПД в Excel (Python 3.9+)."""
import argparse
import os
import re
import sys
import sqlite3
from collections import Counter
from contextlib import closing
import tempfile
import zipfile
import zlib
import xml.etree.ElementTree as ET
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.utils import quote_sheetname

APP_PATH = Path(sys.executable) if hasattr(sys, "_MEIPASS") else Path(__file__).resolve()
if hasattr(sys, "_MEIPASS") and os.path.isdir(os.path.join(sys._MEIPASS, "tcl", "tcl8.6")):
    sys.frozen = True
    os.environ["TCL_LIBRARY"] = os.path.join(sys._MEIPASS, "tcl", "tcl8.6")
    os.environ["TK_LIBRARY"] = os.path.join(sys._MEIPASS, "tcl", "tk8.6")

# Дополняйте эти наборы при появлении новых имён в выгрузке оператора ЭДО.
GROUPS = {"НомСредИдентТов", "ItemIdentificationNumber", "ItemIdentificationNumbers"}
PACKAGES = {"ИдентТрансУпак", "TransPackageId"}
UNITS = {"КИЗ", "Unit"}
DOCUMENT_EXTENSIONS = {".xml", ".sgn", ".mxl"}
EXTENSIONS = DOCUMENT_EXTENSIONS | {".zip"}
ZIP_XML_PREFIX = "ON_NSCHFDOPPR"
# Фильтры диалога управляют видимостью файлов. Разбор УПД использует EXTENSIONS.
UPD_PATTERNS = ("*.zip", "*.xml", "*.sgn", "*.mxl")
EXCEL_PATTERNS = (
    "*.xlsx", "*.xls", "*.xlsm", "*.xlsb", "*.xltx", "*.xltm", "*.xlt",
    "*.xlam", "*.xla", "*.xlw", "*.xlm", "*.xl*", "*.csv", "*.ods",
    "*.dif", "*.slk", "*.prn", "*.dbf", "*.tsv",
)
FILE_TYPES = [
    ("УПД и Excel", UPD_PATTERNS + EXCEL_PATTERNS),
    ("Архивы УПД", ("*.zip",)),
    ("Документы УПД", UPD_PATTERNS),
    ("Excel и таблицы", EXCEL_PATTERNS),
    ("Все файлы", "*.*"),
]

HEADERS = ("ИдентТрансУпак", "КИЗ")


def local(name):
    """Убираем пространство имён у тегов и атрибутов."""
    return name.rsplit("}", 1)[-1]


def parse_xml(data):
    # Парсер учитывает BOM и кодировку из объявления XML.
    try:
        return ET.fromstring(data)
    except (ET.ParseError, LookupError, ValueError) as original:
        for encoding in ("utf-8-sig", "windows-1251"):
            try:
                decoded = data.decode(encoding)
            except UnicodeDecodeError:
                continue
            try:
                return ET.fromstring(decoded)
            except (ET.ParseError, ValueError):
                # Синтаксическую ошибку в корректном UTF-8 перекодировка не исправит.
                break
        raise original


def marking_rows(node):
    """Каждый блок владеет только своими кодами, включая коды под обёртками."""
    tag = local(node.tag)
    if tag in GROUPS:
        attrs = {local(k): v.strip() for k, v in node.attrib.items()}
        packages = [v for k, v in attrs.items() if k in PACKAGES and v]
        units = [v for k, v in attrs.items() if k in UNITS and v]
        nested = []

        def collect(parent):
            for child in parent:
                name = local(child.tag)
                value = (child.text or "").strip()
                if name in GROUPS:
                    nested.append(child)
                elif name in UNITS and value:
                    units.append(value)
                elif name in PACKAGES and value:
                    packages.append(value)
                else:
                    collect(child)

        collect(node)
        # При неоднозначной привязке сохраняем значения раздельно.
        if units and len(set(packages)) == 1:
            for unit in units:
                yield packages[0], unit
            # Явные повторы тега упаковки не теряем при разворачивании блока.
            for extra in packages[1:]:
                yield extra, None
        else:
            for package in packages:
                yield package, None
            for unit in units:
                yield None, unit
        for child in nested:
            yield from marking_rows(child)
    elif tag == "ИдентТрансУпак" and (node.text or "").strip():
        yield node.text.strip(), None
    elif tag == "КИЗ" and (node.text or "").strip():
        yield None, node.text.strip()
    else:
        # Английский Unit вне блока маркировки может означать единицу измерения.
        for child in node:
            yield from marking_rows(child)


def warn(source, error):
    print(f"Предупреждение — {source}: {error}", file=sys.stderr)


def archive_parts(path, source, warn):
    """Титул продавца определяет выгрузку. Другие XML сверяем отдельно."""
    with zipfile.ZipFile(path) as archive:
        sellers, others = [], []
        for item in archive.infolist():
            if item.is_dir():
                continue
            name = item.filename.replace("\\", "/").rsplit("/", 1)[-1].upper()
            if name.startswith(ZIP_XML_PREFIX) and name.endswith(".XML"):
                sellers.append(item)
            elif name.endswith((".XML", ".MXL", ".SGN")):
                others.append(item)

        if not sellers:
            warn(source, f"Нет {ZIP_XML_PREFIX}*.xml. Проверены доступные XML с маркировкой.")
        for item in sellers + others:
            member = item.filename.replace("\\", "/")
            filename = member.rsplit("/", 1)[-1].upper()
            service = filename.startswith(("DP_", "ON_NSCHFDOPPOK", "ON_EMCHD"))
            primary = (not service and not sellers) or item in sellers
            try:
                with archive.open(item) as f:
                    prefix = f.read(1024)
                    # Отделённые подписи и бинарный MXL не содержат открытого XML.
                    if not member.lower().endswith(".xml"):
                        if not prefix.lstrip(b"\xef\xbb\xbf\xff\xfe\x00 \t\r\n").startswith(b"<"):
                            continue
                    data = prefix + f.read()
                root = parse_xml(data)
            except READ_ERRORS as error:
                warn(source, f"Не удалось прочитать {member} ({error})")
                continue
            yield member, primary, root


def source_documents(paths, folder, warn, progress):
    """Один ZIP даёт один лист. Сохраняем поддержку файлов v10."""
    for index, path in enumerate(paths, 1):
        try:
            label = str(path.relative_to(folder))
        except ValueError:
            label = str(path)
        if progress:
            progress(f"Проверка файла {index} из {len(paths)}")
        try:
            if path.suffix.lower() == ".zip":
                yield label, archive_parts(path, label, warn)
            elif not zipfile.is_zipfile(path):
                yield label, [(path.name, True, parse_xml(path.read_bytes()))]
            else:
                # Контейнеры с расширением SGN, MXL или XML.
                with zipfile.ZipFile(path) as z:
                    members = [m for m in z.infolist() if not m.is_dir()
                               and Path(m.filename).suffix.lower() in DOCUMENT_EXTENSIONS]
                    if not members:
                        warn(label, "В контейнере нет файлов XML, SGN или MXL")
                    for member in members:
                        member_label = f"{label} / {member.filename}"
                        try:
                            root = parse_xml(z.read(member))
                        except READ_ERRORS as error:
                            warn(member_label, error)
                            continue
                        yield member_label, [(member.filename, True, root)]
        except READ_ERRORS as error:
            warn(label, error)


READ_ERRORS = (OSError, EOFError, ET.ParseError, ValueError, LookupError,
               zipfile.BadZipFile, zlib.error, RuntimeError)


def folder_files(folder, warn):
    for directory, dirs, names in os.walk(folder, onerror=lambda e: warn(folder, e)):
        dirs.sort()
        for name in sorted(names):
            path = Path(directory) / name
            if path.suffix.lower() in EXTENSIONS:
                yield path


def save_numbered(temporary, folder, stem="result", index=2):
    """Публикуем готовую книгу под свободным именем, даже при двух запусках."""
    while True:
        suffix = "" if index == 1 else f"_{index}"
        candidate = folder / f"{stem}{suffix}.xlsx"
        try:
            # В Windows rename отказывается заменять существующий файл.
            # На других системах такую же защиту даёт создание жёсткой ссылки.
            if os.name == "nt":
                temporary.rename(candidate)
            else:
                os.link(temporary, candidate)
            return candidate
        except FileExistsError:
            index += 1


def excel_length(text):
    return len(text.encode("utf-16-le")) // 2


def sheet_name(label, used):
    path = Path(label.replace("\\", "/"))
    name = path.stem
    # Короткие имена помещаются целиком. В длинном имени архива ЭДО
    # сохраняем номер с символом №, без даты и номера копии при скачивании.
    if path.suffix.lower() == ".zip" and excel_length(name) > 31:
        number = re.search(r"№\s*([^\s№]+)", name)
        if number:
            name = "№" + number.group(1)
    name = "".join("_" if c in r"[]:*?/\\" or ord(c)<32 else c for c in name)
    name = name.strip(" '") or "УПД"
    index = 1
    while True:
        suffix = "" if index == 1 else f" ({index})"
        limit = 31 - len(suffix)
        title = name
        if excel_length(name) > limit:
            left, right = name[:limit//2], name[-(limit-1-limit//2):]
            while excel_length(left+"…"+right) > limit:
                if excel_length(left) > excel_length(right):
                    left = left[:-1]
                else:
                    right = right[1:]
            title = left + "…" + right
        title += suffix
        if title.casefold() not in used:
            used.add(title.casefold())
            return title
        index += 1


def new_sheet(book, title, label):
    from openpyxl.comments import Comment
    sheet = book.create_sheet(title)
    sheet.freeze_panes = "A2"
    sheet.column_dimensions["A"].width = 35
    sheet.column_dimensions["B"].width = 65
    sheet.row_dimensions[1].height = 23
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:1"
    first, second = [styled(sheet, v, NAVY, WHITE, bold=True) for v in HEADERS]
    first.comment = Comment(label, "UPDCHZ")
    first.comment.width = 390
    first.comment.height = 110
    sheet.append([first, second])
    return sheet


REPORT = "Проверка дублей"
REPORT_HEADERS = ("№ УПД", "Код маркировки", "№ УПД задвоенный", "Код маркировки")
DATA_LIMIT = 1_048_575
REPORT_LIMIT = 32_000  # По две ссылки в строке, на листе Excel их не более 65 530.
KINDS = ("КИТУ", "КИЗ")


def document_number(root):
    """Реквизиты титула продавца в новых и старых форматах УПД."""
    for node in root.iter():
        if local(node.tag) in ("СвСчФакт", "СвСчФ", "Документ", "УПД"):
            attrs = {local(k): v.strip() for k, v in node.attrib.items()}
            for name in ("НомерДок", "НомерСчФ", "НомерУПД"):
                if attrs.get(name):
                    return attrs[name]
    return ""


def number_or_name(label, numbers):
    if len(numbers) == 1:
        return next(iter(numbers))
    name = Path(label.replace("\\", "/")).stem
    match = re.search(r"№\s*([^\s№]+)", name)
    return match.group(1) if match else name


def party(root, tag):
    for node in root.iter():
        if local(node.tag) != tag:
            continue
        for child in node.iter():
            attrs = {local(k): v.strip() for k, v in child.attrib.items()}
            if attrs.get("НаимОрг"):
                return attrs["НаимОрг"], attrs.get("ИННЮЛ", "")
            if attrs.get("ИННФЛ"):
                fio = next((el for el in child.iter() if local(el.tag) == "ФИО"), None)
                name = " ".join(fio.get(k, "") for k in ("Фамилия", "Имя", "Отчество")).strip() if fio is not None else ""
                return ("ИП " + name if name else ""), attrs["ИННФЛ"]
    return "", ""


def counterpart(root, our_inn):
    buyer = party(root, "СвПокуп")
    if our_inn and buyer[1] == our_inn:
        return party(root, "СвПрод")
    return buyer


def archive_rows(parts, label, numbers, counts, warn, parties, our_inn):
    """Точное сравнение в пределах одного ZIP. Порядок задаёт первое появление."""
    records = {}
    linked_packs = set()
    for member, primary, root in parts:
        if primary:
            number = document_number(root)
            if number:
                numbers.add(number)
        recorded = False
        for pack, unit in marking_rows(root):
            if primary and not recorded:
                parties.append((number, *counterpart(root, our_inn)))
                recorded = True
            # КИТУ в паре с КИЗ — его родитель. У разных КИЗ он может быть общим.
            key = (1, unit) if unit is not None else (0, pack)
            if not primary:
                # В служебных файлах могут цитироваться те же коды. Они
                # не добавляют к отгрузке ни повторов, ни посторонних кодов.
                if key in records or (not unit and pack in linked_packs):
                    counts["removed"] += 1
                continue
            if key in records:
                counts["removed"] += 1
                old_pack, _ = records[key]
                if unit and pack and old_pack != pack:
                    if not old_pack:
                        records[key] = (pack, unit)
                        linked_packs.add(pack)
                    else:
                        warn(label, f"КИЗ {unit} указан с КИТУ {old_pack} и {pack}. "
                                    f"Оставлена первая связь. Проверьте {member}.")
                        records.setdefault((0, pack), (pack, None))
                continue
            records[key] = (pack, unit)
            if unit and pack:
                linked_packs.add(pack)
    if len(numbers) > 1:
        warn(label, "В одном ZIP несколько номеров УПД. Коды объединены на листе архива.")
    for pack, unit in records.values():
        if unit is None and pack in linked_packs:
            counts["removed"] += 1
            continue
        yield pack, unit


def scan(db, paths, folder, warn, progress, documents, our_inn, metadata=None):
    """Строки хранятся во временной базе до окраски обоих листов каждой пары."""
    db.execute("""CREATE TABLE data(
        doc INTEGER, seq INTEGER, pack TEXT, unit TEXT,
        PRIMARY KEY(doc,seq)) WITHOUT ROWID""")
    labels, numbers, counts = {}, {}, Counter()
    for doc, (label, parts) in enumerate(source_documents(paths, folder, warn, progress), 1):
        ids = set()
        parties = []
        try:
            if label.lower().endswith(".zip"):
                rows = archive_rows(parts, label, ids, counts, warn, parties, our_inn)
            else:
                root = parts[0][2]
                number = document_number(root)
                if number:
                    ids.add(number)
                parties.append((number, *counterpart(root, our_inn)))
                rows = marking_rows(root)
            with db:
                cur = db.executemany("INSERT INTO data VALUES(?,?,?,?)", (
                    (doc, i, p, u) for i, (p, u) in enumerate(rows, 1)))
            if cur.rowcount:
                labels[doc] = label
                numbers[doc] = number_or_name(label, ids)
                documents.extend((n or numbers[doc], name, inn) for n, name, inn in parties)
                if metadata is not None:
                    # Do not present an archive containing multiple title documents as a single UPD.
                    number = next(iter(ids)) if len(ids) == 1 else ''
                    identities = {(name, inn) for _, name, inn in parties}
                    name, inn = next(iter(identities)) if len(identities) == 1 else ('', '')
                    metadata[doc] = dict(key=str(doc), number=number, label=label, name=name, inn=inn)
            else:
                warn(label, "КИЗ и КИТУ для выгрузки не найдены.")
        except READ_ERRORS as error:
            warn(label, f"Ошибка чтения документа ({error})")
    return labels, numbers, counts["removed"]


def compare(db):
    # Один код внутри одного источника участвует в сравнении лишь один раз.
    # Значения TEXT COLLATE BINARY оставляют регистр и начальные нули значимыми.
    db.executescript("""
        CREATE TABLE codes (
            kind INTEGER, code TEXT COLLATE BINARY, doc INTEGER, pos INTEGER,
            PRIMARY KEY(kind,code,doc)) WITHOUT ROWID;
        INSERT OR IGNORE INTO codes
           SELECT 0,pack,doc,seq FROM data WHERE pack IS NOT NULL ORDER BY doc,seq;
        INSERT OR IGNORE INTO codes
           SELECT 1,unit,doc,seq FROM data WHERE unit IS NOT NULL ORDER BY doc,seq;
        CREATE TABLE matches AS
           SELECT kind,code,COUNT(*) AS n FROM codes
           GROUP BY kind,code HAVING COUNT(*) > 1;
        CREATE UNIQUE INDEX match_key ON matches(kind,code);
        CREATE TABLE marked AS
           SELECT c.doc,c.kind,c.code,c.pos FROM matches m
           JOIN codes c ON c.kind=m.kind AND c.code=m.code;
        CREATE INDEX ix_by_doc ON marked(doc);
    """)
    return db.execute("""SELECT COALESCE(SUM(kind=0),0), COALESCE(SUM(kind=1),0),
                         COALESCE(SUM(n*(n-1)/2),0) FROM matches""").fetchone()


def report_details(db):
    # Только разные документы. Условие a.doc < b.doc исключает зеркальные пары.
    return db.execute("""
        SELECT m.kind,m.code,a.doc,a.pos,b.doc,b.pos
        FROM matches m
        JOIN codes a ON a.kind=m.kind AND a.code=m.code
        JOIN codes b ON b.kind=m.kind AND b.code=m.code AND b.doc>a.doc
        ORDER BY m.kind DESC,m.code,a.doc,b.doc
    """)


NAVY = "163047"
TEAL = "106C70"
MUTED = "445D74"
RED = "A82436"
AMBER = "854914"
RED_BG = "FDE2E2"
AMBER_BG = "FFF0CB"
WHITE = "FFFFFF"
LIGHT = "F0F5F9"


def text_cell(sheet, value):
    cell = WriteOnlyCell(sheet, value=value)
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


ALERT_FILL = PatternFill("solid", fgColor=RED_BG)
ALERT_FONT = Font(name="Calibri", size=11, bold=True, color=RED)


def code_cell(sheet, value, duplicate):
    cell = text_cell(sheet, value)
    cell.number_format = "@"
    if duplicate:
        cell.fill = ALERT_FILL
        cell.font = ALERT_FONT
    return cell


def write_data(db, book, labels, used, progress):
    sheet_names = {}
    count = units = 0
    # Один и тот же родитель у нескольких КИЗ считается один раз на УПД.
    packages = db.execute("SELECT COUNT(*) FROM codes WHERE kind=0").fetchone()[0]
    for i, (doc, label) in enumerate(labels.items(), 1):
        if progress:
            progress(f"Запись УПД {i} из {len(labels)}")
        marked = set(db.execute("SELECT kind,code FROM marked WHERE doc=?", (doc,)))
        sheet = None
        for seq, p, u in db.execute("SELECT seq,pack,unit FROM data WHERE doc=? ORDER BY seq", (doc,)):
            if (seq-1) % DATA_LIMIT == 0:
                if sheet is not None:
                    sheet.auto_filter.ref = f"A1:B{DATA_LIMIT+1}"
                    sheet.close()
                title = sheet_name(label, used)
                sheet_names[doc, (seq-1)//DATA_LIMIT] = title
                sheet = new_sheet(book, title, label)
            sheet.append([code_cell(sheet, p, (0,p) in marked),
                          code_cell(sheet, u, (1,u) in marked)])
            units += int(u is not None)
            count += 1
        if sheet is not None:
            sheet.auto_filter.ref = f"A1:B{(seq-1)%DATA_LIMIT+2}"
            sheet.close()
    return sheet_names, count, packages, units


def styled(sheet, value, bg, fg, *, bold=False, size=11, link=False, align="left"):
    c = text_cell(sheet, value)
    # Стили повторяются во всём отчёте. Кэш ограничен текущим листом.
    if not hasattr(sheet, "_upd_styles"):
        sheet._upd_styles = {}
    key = (bg, fg, bold, size, link, align)
    if key not in sheet._upd_styles:
        sheet._upd_styles[key] = (
            PatternFill("solid", fgColor=bg),
            Font(name="Calibri", size=size, bold=bold, color=fg,
                 underline="single" if link else None),
            Alignment(horizontal=align, vertical="center",
                      indent=1 if align == "left" else 0, shrink_to_fit=True))
    c.fill, c.font, c.alignment = sheet._upd_styles[key]
    return c


def start_report(sheet, dcount, totals, removed, warning_count, page, pages):
    packs, units, pairs = totals
    if pairs:
        status, bg, fg = "Найдены задвоения между УПД", RED_BG, RED
    elif dcount < 2:
        status, bg, fg = "Недостаточно УПД с кодами для сравнения", AMBER_BG, AMBER
    elif warning_count:
        status, bg, fg = "Среди проверенных УПД задвоений не найдено", AMBER_BG, AMBER
    else:
        status, bg, fg = "Задвоений между УПД не найдено", "D6F1E7", "10614F"
    if pages > 1:
        status += f"    •    Часть {page} из {pages}"
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.sheet_properties.tabColor = fg
    sheet.sheet_format.defaultRowHeight = 21
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = "9"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:4"
    sheet.freeze_panes = "A5"
    for letter, width in zip("ABCD", (24, 48, 26, 48)):
        sheet.column_dimensions[letter].width = width
    for i, h in enumerate((33, 25, 22, 26), 1):
        sheet.row_dimensions[i].height = h
    for i in range(1,4):
        sheet.merged_cells.add(f"A{i}:D{i}")
    sheet.append([styled(sheet, status, bg, fg, bold=True, size=16)])
    info = (f"УПД с кодами — {dcount}     •     Совпало КИЗ — {units}     •     "
            f"Совпало КИТУ — {packs}     •     Исключено повторов в ZIP — {removed}")
    sheet.append([styled(sheet, info, WHITE, NAVY, bold=True)])
    if warning_count:
        note = f"Есть предупреждения ({warning_count}). Проверьте сообщения в окне приложения."
    elif pairs:
        note = "Нажмите на номер УПД для перехода к коду. Каждая пара документов показана один раз для каждого общего кода."
    else:
        note = "Сравнение выполнено по полным значениям КИЗ и КИТУ с учётом регистра и ведущих нулей."
    sheet.append([styled(sheet, note, AMBER_BG if warning_count else LIGHT,
                         AMBER if warning_count else MUTED, size=10)])
    sheet.append([styled(sheet, val, NAVY if i<2 else TEAL, WHITE, bold=True)
                  for i,val in enumerate(REPORT_HEADERS)])


def linked_number(sheet, numbers, titles, doc, seq, kind, bg):
    part, offset = divmod(seq-1, DATA_LIMIT)
    name = titles[doc,part]
    address = f"{'AB'[kind]}{offset+2}"
    cell = styled(sheet, numbers[doc], bg, "115B85", link=True, bold=True)
    cell.number_format = "@"
    cell.hyperlink = Hyperlink(ref="A1", location=f"{quote_sheetname(name)}!{address}",
                               tooltip=f"{KINDS[kind]}  ·  {name}  ·  {address}")
    return cell


def write_report(db, reports, numbers, titles, totals, removed, warning_count, progress):
    details = iter(report_details(db))
    written = 0
    for page, sheet in enumerate(reports, 1):
        start_report(sheet, len(numbers), totals, removed, warning_count, page, len(reports))
        n = min(REPORT_LIMIT, totals[2]-written)
        for i in range(n):
            kind, code, left, lpos, right, rpos = next(details)
            bg = LIGHT if i%2 else WHITE
            values = []
            for doc, pos in ((left,lpos),(right,rpos)):
                num = linked_number(sheet, numbers, titles, doc, pos, kind, bg)
                value = styled(sheet, code, bg, RED, bold=True)
                value.number_format = "@"
                values.extend((num, value))
            sheet.append(values)
            written += 1
            if progress and written % 2000 == 0:
                progress(f"Запись совпадений: {written} из {totals[2]}")
        if n:
            sheet.auto_filter.ref = f"A4:D{n+4}"
        sheet.close()


def export(folder, output=None, warn=warn, selected=None, progress=None, on_saved=None, our_inn=""):
    messages = []
    def report_error(label, error):
        messages.append(label)
        warn(label, error)

    paths = list(folder_files(folder, report_error)) if selected is None else list(selected)
    with tempfile.TemporaryDirectory(prefix="UPDCHZ_") as d, closing(
            sqlite3.connect(str(Path(d)/"codes.sqlite"))) as db:
        documents = []
        metadata = {}
        labels, numbers, removed = scan(db, paths, folder, report_error, progress, documents, our_inn, metadata)
        documents_count = len(labels)
        if not labels:
            return f"Найдено файлов: {len(paths)}. Коды маркировки не найдены. Отчёт не создан."
        if progress:
            progress("Сравнение КИЗ и КИТУ между УПД…")
        totals = compare(db)
        book = Workbook(write_only=True)
        used = {"history"}
        reports = []
        if len(paths) > 1 or documents_count > 1:
            pages = max(1, (totals[2]+REPORT_LIMIT-1)//REPORT_LIMIT)
            for i in range(pages):
                title = REPORT if i == 0 else f"{REPORT} ({i+1})"
                used.add(title.casefold())
                reports.append(book.create_sheet(title))
        titles, count, packages, units = write_data(db, book, labels, used, progress)
        from gismt_sources import attach_sources
        attach_sources(book, titles, metadata)
        if reports:
            write_report(db, reports, numbers, titles, totals, removed, len(messages), progress)
        book.active = 0
    if progress:
        progress("Сохранение отчёта Excel…")
    automatic = output is None
    if automatic:
        from report_names import excel_filename
        output = folder / excel_filename(documents)
    with tempfile.NamedTemporaryFile(dir=output.parent, suffix=".xlsx", delete=False) as tmp:
        temporary = Path(tmp.name)
    try:
        book.save(temporary)
        notice = ""
        try:
            if automatic:
                output = save_numbered(temporary, output.parent, output.stem, 1)
            else:
                temporary.replace(output)
        except PermissionError:
            if automatic:
                raise
            notice = f"Не удалось заменить {output.name}. Создан отдельный отчёт.\n"
            output = save_numbered(temporary, output.parent)
    finally:
        temporary.unlink(missing_ok=True)
    if on_saved:
        on_saved(output)
    summary = (f"{notice}УПД с кодами: {documents_count}. Строк: {count}. "
               f"КИТУ: {packages}. КИЗ: {units}.\n"
               f"Исключено повторов внутри ZIP: {removed}. ")
    if reports:
        if documents_count < 2:
            summary += "Недостаточно УПД для сравнения."
        else:
            summary += f"Кодов, совпавших в разных УПД: {totals[0]+totals[1]}."
    return summary + f"\nОтчёт: {output}"


def setup_windows(root):
    """Устанавливаем значок окна и создаём ярлык для запуска через UPDCHZ_v2.8.exe."""
    import base64
    import subprocess

    folder = Path(os.environ["LOCALAPPDATA"]) / "UPDCHZ"
    folder.mkdir(parents=True, exist_ok=True)
    icon = folder / "UPDCHZ_v2.8.ico"
    data = base64.b64decode(ICON_DATA)
    if not icon.exists() or icon.read_bytes() != data:
        icon.write_bytes(data)
    root.iconbitmap(str(icon))
    root.iconbitmap(default=str(icon))

    script = APP_PATH
    marker = folder / "shortcut_v2.8.txt"
    if marker.is_file() and marker.read_text(encoding="utf-8") == str(script):
        return
    env = dict(os.environ, UPD_SCRIPT=str(script), UPD_ICON=str(icon),
               UPD_DIR=str(script.parent))
    command = r"""
$ErrorActionPreference = 'Stop'
$shell = New-Object -ComObject WScript.Shell
$desktop = [Environment]::GetFolderPath('DesktopDirectory')
$link = Join-Path $desktop 'UPDCHZ 2.8.lnk'
$shortcut = $shell.CreateShortcut($link)
if ((Test-Path -LiteralPath $link) -and ($shortcut.TargetPath -ne $env:UPD_SCRIPT) -and ($shortcut.IconLocation -notlike '*UPDCHZ_v2.8.ico*')) {
    $index = 2
    do {
        $link = Join-Path $desktop ("UPDCHZ 2.8 ({0}).lnk" -f $index)
        $index++
    } while (Test-Path -LiteralPath $link)
    $shortcut = $shell.CreateShortcut($link)
}
$shortcut.Description = 'UPDCHZ 2.8'
$shortcut.TargetPath = $env:UPD_SCRIPT
$shortcut.Arguments = ''
$shortcut.WorkingDirectory = $env:UPD_DIR
$shortcut.IconLocation = $env:UPD_ICON + ',0'
$shortcut.Save()
if (!(Test-Path -LiteralPath $link)) { throw 'Shortcut not created' }
"""
    powershell = Path(os.environ["SystemRoot"]) / "System32/WindowsPowerShell/v1.0/powershell.exe"
    from threading import Thread
    def shortcut():
        try:
            subprocess.run([str(powershell), "-NoProfile", "-NonInteractive", "-Command", command],
                           env=env, creationflags=subprocess.CREATE_NO_WINDOW,
                           capture_output=True, timeout=15, check=True)
            marker.write_text(str(script), encoding="utf-8")
        except (OSError, subprocess.SubprocessError):
            # Shortcut is optional; the application remains usable by launching the EXE.
            pass
    Thread(target=shortcut,daemon=True).start()



def window():
    """Выгрузка идёт в отдельном потоке, все действия с окном — в основном."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    from tkinter.scrolledtext import ScrolledText
    from concurrent.futures import ThreadPoolExecutor

    if os.name == "nt":
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("UPDCHZ.v2.8")
    root = tk.Tk()
    font = ("Segoe UI", 10)
    from fluent_ui import install_fluent, button as make_button, skin_caption, SURFACE, INK
    style = ttk.Style(root)
    install_fluent(root,style)
    if os.name == "nt":
        import subprocess
        try:
            setup_windows(root)
        except (OSError, KeyError, subprocess.SubprocessError, tk.TclError) as error:
            messagebox.showwarning("Оформление УПД",
                "Не удалось настроить значок или ярлык. Приложение доступно через UPDCHZ_v2.8.exe.\n"
                + (str(error) if isinstance(error, (OSError, tk.TclError)) else type(error).__name__),
                parent=root)
    root.title("UPDCHZ 2.8 · УПД и проверка КМ")
    root.after_idle(lambda: skin_caption(root))
    # Respect the work area: a longer history warning must never push the
    # footer below the bottom of a small monitor.
    max_width=max(400,root.winfo_screenwidth()-20)
    max_height=max(400,root.winfo_screenheight()-65)
    if os.name == "nt":
        try:
            from ctypes import wintypes
            rect=wintypes.RECT()
            if ctypes.windll.user32.SystemParametersInfoW(48,0,ctypes.byref(rect),0):
                max_width=min(max_width,max(400,rect.right-rect.left-20))
                max_height=min(max_height,max(400,rect.bottom-rect.top-45))
        except (OSError,AttributeError):
            pass
    root.maxsize(max_width,max_height)
    root.minsize(min(700,max_width),min(640,max_height))
    root.geometry(f"{min(940,max_width)}x{min(830,max_height)}")
    panel = ttk.Frame(root, padding=6,style="Background.TFrame")
    panel.pack(fill="both", expand=True)
    extraction = ttk.Frame(panel,style="Card.TFrame",padding=6)
    extraction.pack(fill="x",pady=(0,5))
    status = tk.StringVar(value="Выберите УПД или добавьте коды для проверки ниже.")
    pool = ThreadPoolExecutor(max_workers=1)

    def choose_files():
        # Файловый диалог показывает документы и поддерживает множественный выбор.
        names = filedialog.askopenfilenames(
            parent=root, title="Выберите архивы ZIP или отдельные УПД",
            initialdir=str(APP_PATH.parent),
            filetypes=FILE_TYPES)
        if not names:
            return
        selected = [Path(name) for name in names if Path(name).suffix.lower() in EXTENSIONS]
        if not selected:
            messagebox.showinfo(
                "Выбор УПД", "Таблицы Excel видны для справки. Для выгрузки кодов "
                "выберите архив ZIP или файл XML, SGN, MXL.", parent=root)
            return
        folder = selected[0].parent
        start(folder, selected)

    def start(folder, selected=None):
        from gismt_tk import load_inn
        warnings = []
        log.configure(state="normal")
        log.delete("1.0", "end")
        log.configure(state="disabled")
        status.set(f"Обработка выбранных файлов: {len(selected)}" if selected else f"Обработка папки {folder}")
        for button in buttons:
            button.configure(state="disabled")
        root.protocol("WM_DELETE_WINDOW", lambda: messagebox.showinfo(
            "Обработка", "Дождитесь окончания выгрузки.", parent=root))
        # Только основной поток обновляет элементы Tk.
        from queue import SimpleQueue
        messages = SimpleQueue()
        saved = []
        check_last.configure(state="disabled")
        log.pack_forget()
        job = pool.submit(export, folder, None,
                          lambda source, error: warnings.append(f"{source}: {error}"),
                          selected=selected, progress=messages.put, on_saved=saved.append, our_inn=load_inn())

        def check():
            last=None
            while not messages.empty():
                last=messages.get()
            if last is not None:
                status.set(last)
            if not job.done():
                root.after(150, check)
                return
            for button in buttons:
                button.configure(state="normal")
            root.protocol("WM_DELETE_WINDOW", close)
            try:
                status.set(job.result())
                if saved:
                    check_last.configure(command=lambda: open_upd(saved[0]))
                    check_last.configure(state="normal")
            except PermissionError as error:
                status.set(f"Не удалось сохранить отчёт. Проверьте права на запись в папку {folder}. {error}")
            except Exception as error:
                status.set(f"Ошибка выгрузки: {error}")
            if warnings:
                log.pack(after=saved_row,fill="x")
            log.configure(state="normal")
            log.insert("end", f"Предупреждений: {len(warnings)}\n" + "\n".join(warnings))
            log.configure(state="disabled")

        check()

    from app_identity import show_splash, show_about
    heading=ttk.Frame(extraction)
    heading.pack(fill="x")
    ttk.Label(heading,text="Извлечение КИЗ и КИТУ из УПД",style="Title.TLabel").pack(side="left",fill="x",expand=True)
    style.layout('About.TButton',[('Button.border',{'sticky':'nsew','children':[
        ('Button.padding',{'sticky':'nsew','children':[('Button.label',{'sticky':'nsew'})]})]})])
    style.configure('About.TButton',font=('Segoe UI',9),padding=(6,2),background='#E8EFF8',
                    bordercolor='#C5D8EE',foreground=INK)
    ttk.Button(heading,text="ⓘ  О программе",style='About.TButton',
               command=lambda:show_about(root,ICON_DATA)).pack(side="right")
    actions = ttk.Frame(extraction)
    actions.pack(fill="x", pady=4)
    buttons = (
        make_button(actions,"Выбрать УПД / ZIP",command=choose_files,style="SoftGreen.TButton",icon="folder"),
        make_button(actions,"Сравнение КМ",command=lambda: toggle_compare(),icon="compare"),
    )
    for button in buttons:
        button.pack(side="left", padx=2, fill="x",expand=True)
    saved_row = ttk.Frame(extraction)
    saved_row.pack(fill="x")
    check_last = make_button(saved_row,"Коды из УПД ↓",state="disabled",style="SoftGreen.TButton")
    check_last.pack(side="right")
    info = ttk.Label(saved_row, textvariable=status, wraplength=475)
    info.pack(side="left",fill="x",expand=True)
    def wrap_info(event):
        width=max(200,event.width-195)
        if str(info.cget("wraplength"))!=str(width):
            info.configure(wraplength=width)
    extraction.bind("<Configure>",wrap_info)
    log = ScrolledText(extraction,font=font,width=65,height=2,wrap="word",state="disabled",background=SURFACE,foreground=INK,relief="flat",bd=0)


    from gismt_tk import build_gismt_panel
    main_view = ttk.Frame(panel,style="Background.TFrame")
    main_view.pack(fill="both",expand=True)
    load_upd, remember, checking = build_gismt_panel(main_view)
    comparison = None
    in_compare = False
    def toggle_compare():
        nonlocal comparison,in_compare
        if in_compare:
            comparison.pack_forget()
            main_view.pack(fill="both",expand=True)
            in_compare=False
            buttons[1].configure(text="Сравнение КМ")
            return
        if comparison is None:
            from comparison_ui import ComparisonPanel
            comparison=ComparisonPanel(panel)
        main_view.pack_forget()
        comparison.pack(fill="both",expand=True)
        in_compare=True
        buttons[1].configure(text="← Назад")

    def open_upd(path):
        if in_compare:
            toggle_compare()
        load_upd(path)

    def close():
        if checking() or (comparison is not None and comparison.busy):
            messagebox.showinfo("Проверка КМ", "Дождитесь окончания проверки.", parent=root)
            return
        remember()
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", close)
    root.after_idle(lambda: show_splash(root,ICON_DATA))
    root.mainloop()
    pool.shutdown()


def main():
    if getattr(sys, "frozen", False):
        from activation import ensure_activation
        if not ensure_activation(APP_PATH, ICON_DATA):
            return 1
    if len(sys.argv) == 1:
        window()
        return
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", nargs="?", type=Path, default=Path.cwd(),
                        help="папка с УПД, точка для текущей папки")
    args = parser.parse_args()
    folder = args.folder.resolve()
    if not folder.is_dir():
        parser.error(f"папка не найдена: {folder}")
    try:
        from gismt_tk import load_inn
        print(export(folder, our_inn=load_inn()))
    except OSError as error:
        parser.exit(1, f"Не удалось сохранить отчёт: {error}\n")


# Встроенный значок Windows в нескольких разрешениях.
ICON_DATA = """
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
gAAAAAEAIAAAAAAAAEAAAAAAAAAAAAAAAAAAAAAAAAAE7f7/A+3+/wPt/v8E7f7/A+3+/wTt/v8E7v7/BO7+/wTt/v8C7v7/
Au3+/wTt/v8D7f7/Au3+/wTu/v8E7v7/A+7+/wPt/v8D7f7/Au7+/wTt/v8E7v7/BO7+/wLu/v8D7v7/BO7+/wPt/v8E7f7/
A+3+/wPt/v8C7f7/A+3+/wPt/v8E7v7/BO7+/wTt/v8D7f7/BO3+/wTu/v8E7v7/BO7+/wTt/v8D7f7/BO3+/wTt/v8E7v7/
BO7+/wTu/v8E7v7/BO7+/wTu/v8E7v7/BO3+/wTt/v8E7v7/BO7+/wTu/v8E7v7/BO7+/wTt/v8E7v7/BO3+/wTt/v8E7v7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wPt/v8D7f7/
A+3+/wLt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
A+3+/wLs/f8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/A+3+/wPs/f8C7P3/
BO3+/wTt/v8D7f7/A+3+/wLs/f8C7P3/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wLs/f8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8D7P3/A+z9/wTt/v8E7f7/BO3+/wTt/v8C7P3/
Auz9/wTt/v8E7f7/BO3+/wPt/v8D7P3/A+z9/wPs/f8D7P3/A+z9/wTt/v8E7f7/BO3+/wPt/v8C7P3/Auz9/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/Auz9/wLs/f8E7f7/BO3+/wPs/f8C7P3/A+3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/A+3+/wTt/v8D7f7/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8D7P3/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8C7P3/Auz9/wPs/f8C7P3/A+3+/wTt/v8E7f7/A+3+/wPt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8C7P3/Auz9/wLs/f8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wLs/f8C7P3/A+3+/wTt/v8E7f7/
A+3+/wPt/v8C7P3/Auz9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8E7f7/BO3+/wLs/f8C7P3/
BO3+/wTt/v8D7f7/A+3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wLs/f8C7P3/Auz9/wLs/f8E7f7/BO3+/wTt/v8E7f7/A+z9/wLs/f8E7f7/BO3+/wTt/v8E7f7/
A+3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wTt/v8D7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/A+3+/wPs/f8D7P3/
BO3+/wTt/v8E7f7/A+3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/Auz9/wPt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wLs/f8E7f7/BO3+/wPs/f8D7P3/A+z9/wTt/v8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPs/f8D7P3/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wLs/f8D7P3/A+z9/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPt/v8C7P3/A+3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/Auz9/wLp+v8C6fr/
BOr6/wTq+v8E6vr/BOr6/wTq+v8E6vv/BOn6/wTr/P8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wLs/f8C7P3/
A+z9/wTt/v8E6/z/Auj5/wHo+f8D6fr/A+n6/wTp+v8E6fr/A+n6/wTp+v8E6vr/BO3+/wTt/v8C7P3/Auz9/wPt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wLs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/Auz9/wPs/f8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTu/v8D+v//BPz//wX8//8F/P//Bfz//wX8//8E/P//BPz//wT9//8E9f7/
A+v+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/Auz9/wLs/f8D7P7/A/b//wP9//8D/P//A/z//wP8//8F/f//
Bf3//wX9//8E/f//BPv//wTu/v8D7f7/Auz9/wLs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPs/f8C7P3/
BO3+/wTt/v8E7f7/A+3+/wPt/v8E7f7/BO3+/wPt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/Auv8/wTw//8F4/L/
BWJp/wRWW/8EWV//BFle/wRZXv8EWV7/BFhe/wRaYP8ETVL/Bp2n/wP3//8D6vv/BO3+/wPs/f8D7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/f8D6vv/BPf//weZo/8FU1j/BWBl/wVeYv8FXWL/BV1i/wVdY/8FXmP/BFtf/wdobf8G4/P/A+///wLr/P8C7P3/
A+3+/wPt/v8E7f7/BO3+/wPs/f8C7P3/A+3+/wTt/v8D7P3/Auz9/wTt/v8E7f7/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BOz9/wPo+f8D7v//Bdnn/wIQEP8AAAD/AAEB/wAAAP8AAAD/AAAA/wAAAP8ABAT/
AAAA/wVtdP8F/v//A+n6/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BOn6/wT9//8GYmf/AAAA/wAEBP8AAAD/
AAAA/wAAAP8AAAD/AAEB/wAAAP8DDxD/B9no/wPu//8C6Pj/A+z9/wTt/v8D7f7/BO3+/wTt/v8D7P3/Auz9/wLs/f8E7f7/
A+z9/wLs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTv/v8F+/7/
Bf///wfr7v8CFRb/AAAA/wAFBf8AAAD/AAAA/wAAAP8AAAD/AAQE/wAAAP8EbXT/BP7//wTp+v8E7f7/BO3+/wPs/f8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTp+v8E/f//BmJm/wAAAP8ABAT/AAAA/wAAAP8AAAD/AAAA/wAFBf8AAAD/AxYX/wfr7/8C////
Avn+/wPu/v8E7f7/BO3+/wTt/v8C7P3/Auz9/wLs/f8C7P3/BO3+/wPs/f8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BOz9/wTy//8F1uX/B1xg/wdcYf8HVVr/AQgI/wAAAP8BBwf/BX6D/wWPlv8Ei5L/
BYuT/wSNlf8EhIz/BLjF/wT0//8E6/z/BO3+/wTt/v8E7f7/A+z9/wTt/v8D7f7/BO3+/wTt/v8E6/z/BPT//wazv/8Egoj/
BIqS/wSIkf8EiJD/BIyU/wV8g/8CCAj/AAAA/wEGB/8FT1T/BFRa/wZVWv8E1+X/AvH//wTs/f8D7f7/Auz9/wLs/f8C7P3/
Auz9/wLs/f8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTr/P8E9f//
BcjV/wEBAf8AAAD/AAEB/wAEBP8AAAD/Ag4P/wbl5v8E////BPz+/wT+//8E/f//A/7//wP1/v8E7P7/A+3+/wPt/v8E7f7/
BO3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wPr/v8C9v//BP7//wT9//8D/f//BPz+/wT///8G5ur/AxAR/wAAAP8AAwT/
AAEB/wAAAP8CAwL/B8vY/wP1//8C6vv/Auz9/wLs/f8E7f7/BO3+/wPt/v8D7f7/A+z9/wPt/v8E7f7/A+3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E6/z/BPX//wTJ1/8BBQX/AAMD/wAEBP8AAQH/AAAA/wMKCf8F0d//
A+///wTo+f8E6fr/BOn6/wTp+v8D6vv/A+3+/wPs/f8D7f7/BO3+/wTt/v8E7f7/Auz9/wLs/f8D7f7/BO3+/wPt/v8C7P3/
Aur7/wTp+v8E6fr/A+n5/wTo+f8D7///B9Pj/wQLDP8AAAD/AQEB/wAEBP8AAgP/AgcH/wbN2v8E9P//A+v8/wLs/f8C7P3/
BO3+/wTt/v8E7f7/A+3+/wLs/f8C7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BOv8/wT1//8Eydb/AQIC/wAAAP8CBwf/CZGZ/wajrv8Hoq3/BOX1/wPv//8E7f7/BO3+/wPt/v8E7f7/BO3+/wPt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8C7P3/Auz9/wLs/f8D7P3/BO///wXm9/8HpK//
BqWv/weJlP8BAwP/AAAA/wIEBP8GzNn/BPX//wTr/P8D7f7/A+3+/wPs/f8D7P3/BO3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTr/P8E9f//BMnW/wECAv8AAAD/AwsL/wfh5f8D////
BPn9/wTv/v8E7f7/BO3+/wPt/v8C7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7v7/BPn9/wT///8F19z/AQQE/wAAAP8CBAT/Bc3Z/wT1//8E6/z/
BO3+/wTt/v8E7f7/A+3+/wLs/f8C7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E6/z/BPX//wXJ1v8CAgP/AAAA/wIKCv8H0d//BPD//wTo+f8E7f3/A+3+/wPt/v8C7P3/A+3+/wTt/v8E7f7/
BO3+/wPs/f8D6/z/A+v8/wLr/P8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8D7P3/BO3+/wPt/v8E7f7/A+3+/wTt/v8E7f7/
BO3+/wTo+f8E8f//BcjW/wIEBP8AAAD/AgQE/wbN2f8E9f//BOv8/wPt/v8E7f7/BO3+/wTt/v8C7P3/A+z9/wTt/v8E7f7/
BO3+/wPt/v8E7f7/BO3+/wPs/f8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BOv8/wT1//8Eydb/AQMC/wAAAP8CCgr/
B9Tj/wPz//8E7Pz/BO3+/wPs/f8D7P3/A+3+/wTt/v8E7f7/BO3+/wTt/v8D7v7/AfH//wLy//8C7/7/A+z+/wLs/f8D7f7/
BO3+/wTt/v8E7f7/A+3+/wLs/f8C7P3/Auz9/wLs/f8D7f7/BO3+/wTt/v8E6/z/BPX//wXK2f8CBAT/AAAA/wIEBP8Hzdn/
BPX//wTr/P8D7f7/BO3+/wTt/v8E7f7/Auz9/wLs/f8C7P3/A+z9/wTt/v8E7f7/BO3+/wPt/v8C7P3/A+3+/wPs/f8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTr/P8E9f//BMnX/wEGBv8AAQH/Ag4N/wfU4/8D8///BOz8/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7v//BOf4/wXY5v8E1eT/BuDw/wLt//8C7P3/Auz9/wLs/f8D7P3/A+3+/wPt/v8C7P3/A+3+/wPt/v8C7P3/
Auz9/wTt/v8E7f7/BOv8/wT1//8FzNr/AQcI/wABAf8CBwf/Bc3Z/wT1//8E6/z/BO3+/wTt/v8E7f7/A+z9/wLs/f8D7P3/
A+z9/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E6/z/BPX//wXI1f8BAgH/
AAAA/wIJCf8H0+H/A/P//wTs/P8E7f7/A+3+/wTt/v8E7f7/A+z9/wTt/v8E6Pn/BPT//wayvf8DCQj/AQAA/wdrcf8D+///
Auj5/wLs/f8C7P3/A+3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/Auz9/wPs/f8D7P3/BO3+/wTr/P8E9f//BcrZ/wEDA/8AAAD/
AgMD/wXK1/8E9f//BOv8/wPs/f8E7f7/BO3+/wLs/f8E7f7/A+3+/wLs/f8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BOz9/wTy//8G1+b/Blti/wRYXv8GYGb/Bt3s/wTx//8E7P3/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7P7/BPT8/wT///8GvL//AQAA/wAAAP8GZGn/A/3//wLo+f8D7P3/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/
A+3+/wLs/f8C7P3/Auz9/wTt/v8E7Pz/AvH//wXX5v8GUlj/BU5V/wdTWf8F1+X/A/L//wTs/f8E7f7/BO3+/wTt/v8E7f7/
Auz9/wLs/f8C7P3/Auz9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7P7/
BO/+/wT8//8F/f//Bfz//wTv/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTs/f8E6fr/BPH//wert/8HiZH/Bmhu/wAAAP8AAAD/
B2Vr/wT9//8C6Pn/Auz9/wPs/f8E7f7/BO3+/wPt/v8C7P3/Auz9/wPt/v8E7f7/Auz9/wLs/f8E7f7/A+3+/wLs/f8E7/7/
BPr//wT6//8E+v//A+7+/wLs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wLs/f8D7f7/Auz9/wLs/f8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/f8E6fr/A+n6/wTq+/8D7P3/BO3+/wTt/v8E7f7/
BO3+/wTs/v8E8P7/AvT7/wT///8FW2D/AAAA/wAEBP8ABQb/AAAA/wdjaf8D+P//A+b2/wPs/f8C7P3/BO3+/wTt/v8E7f7/
A+z9/wPs/f8D7f7/BO3+/wPt/v8C7P3/A+z9/wTt/v8E7f7/BO3+/wPq+v8E6vv/BOr7/wTt/v8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8C7P3/Auz9/wPt/v8D7f7/BO3+/wTt/v8E7f7/A+3+/wPt/v8D7f7/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wTs/f8D8P//Bdzr/wW0wP8GxNL/BUhN/wAAAP8ABQb/
AAQE/wAAAP8Ha23/A////wL2+/8D7f7/BO3+/wPs/f8C7P3/A+3+/wTt/v8E7f7/Auz9/wPs/f8C7P3/Auz9/wLs/f8E7f7/
A+3+/wLs/f8C7P3/A+z9/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/A+3+/wLs/f8C7P3/A+z9/wTt/v8E7f7/
BO3+/wPt/v8D7P3/A+z9/wLs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8D7P3/BO3+/wTt/v8E7f7/
BO3+/wTs/f8E5vf/BPj//wadp/8CAAD/AQMD/wEBAf8AAAD/AAAA/wQhI/8EIiX/BTg6/wR3ff8Eh4//BOz+/wTt/v8C7P3/
Auz9/wTt/v8E7f7/BO3+/wLs/f8C7P3/A+z9/wTt/v8E7f7/BO3+/wTt/v8D7P3/Auz9/wPs/f8E7f7/BO3+/wPs/f8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPt/v8D7f7/Auz9/wLs/f8E7f7/BO3+/wTt/v8D7f7/A+3+/wPt/v8D7f7/A+z9/wTt/v8E7f7/
A+3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTs/v8C7v7/A/j7/wT///8FqKv/AAAA/wADA/8AAAD/
AAIC/wEAAP8HtL//BvT//wQdH/8AAAD/AyYo/wTo+v8C6fv/Aur6/wLs/f8D7P3/A+z9/wPs/f8C7P3/Auz9/wPt/v8E7f7/
BO3+/wTt/v8E7f7/Auz9/wLs/f8D7f7/BO3+/wPs/f8D7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8C7P3/
BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTs/f8E8P//BeDv/wWVoP8DmKP/CIKK/wRSWP8EX2X/Aycq/wAAAP8BAAD/BrS//wTy//8EGhz/AAAA/wMpK/8E+P//
A/r//wP0/v8C6/3/Auz9/wLs/f8D7P3/Auz9/wLs/f8D7P7/A+z+/wPt/f8D7f7/Auz9/wLs/f8C7P3/A+z9/wLs/f8D7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wTt/v8E7f7/A+3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPt/v8E6/z/BPX//wbJ1/8CBQX/AAAA/wNQU/8D////
A////wZydv8AAAD/AQAA/wizvv8E9///Bqey/wShrP8GkJr/BU1R/wRARP8FhY7/A/f//wLp+v8C7P3/BO3+/wPt/v8C7P3/
Auv9/wLr/f8C7P3/Auz9/wPs/f8D7P3/BO3+/wTt/v8C7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wLs/f8D7f7/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BOv8/wP1//8GyNf/AQUE/wAAAP8DUVP/A////wP///8Gb3L/AAAA/wEAAP8HsLz/BPr//wT1+v8E////
BM/T/wEBAv8AAAD/BFRa/wT7//8C6Pr/A+z9/wPs/f8C7P3/Auz9/wLs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/A+z9/wLs/f8C7P3/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/A+3+/wTs/f8C8P//Bdzs/wZ+hf8DfYT/
B3h//wVwd/8EbXX/CHR6/wR8hf8Fd37/BdDd/wPz//8E5/f/BPP//wbBz/8DBAP/AAAA/wdZXP8H////BOv8/wPt/v8C7P3/
Auz9/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPt/v8E7f7/A+3+/wLs/f8D7P3/A+z9/wTt/v8E7f7/
A+z9/wTt/v8D7f7/A+3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/A+z+/wTw/v8E+vv/BP///wWpq/8AAAD/AAAA/weEhv8C////BPr7/wPw/v8C6/3/
BOz+/wTv//8F5fb/Br7L/wTK1/8HiZH/BCkq/wMjI/8Hm6T/A/n//wPp+f8D7f3/Auz9/wPt/v8D7f7/A+3+/wTt/v8E7f7/
BO3+/wPs/f8C7P3/Auz9/wLs/f8D7f7/BO3+/wPt/v8E7f7/BO3+/wPs/f8E7f7/A+z9/wPs/f8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/A+z9/wPt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/
A+X2/wT4//8FnKf/AQAA/wEAAP8HeoL/Avn//wLj9f8C6/z/Auz9/wPs/v8D7P7/BO/+/wTz+/8E////BJmg/wAAAP8AAAD/
BoiP/wT///8C6/v/Au39/wLr/v8D7P7/Auz9/wLs/f8D7P3/A+z9/wTt/v8E7f7/A+3+/wLs/f8C7P3/A+z9/wPt/v8E7f7/
A+3+/wPs/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPt/v8D7f7/A+z9/wLs/f8C7P3/
BO3+/wTt/v8E7f7/Auz9/wPs/f8E7f7/A+3+/wTt/v8C7P3/Auz9/wLr/P8D8f//Btjn/wiptf8IqbP/Bs7c/wLw//8C6vz/
Auz9/wLs/f8C6/7/Auz9/wPs/f8E6Pj/A/n//wWXov8CAAD/AQAA/weGjP8F8v//Bd/u/wPq+v8C7P7/Auv+/wLs/f8C7P3/
Auz9/wLs/f8E7f7/BO3+/wTt/v8D7P3/A+3+/wPt/v8C7P3/A+3+/wTt/v8D7P7/Auv+/wPs/v8D7f7/A+3+/wTt/v8E7f7/
A+3+/wPt/v8D7f7/BO3+/wTt/v8D7f7/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wLq+/8D6vv/BOv8/wTt/v8E7f7/
A+z9/wTt/v8E7f7/BOz+/wTx/v8E+v//BPv//wTz//8D7P7/Auz9/wPs/v8D7f3/Auz+/wPs/v8C7P3/A+z+/wLt//8F5PT/
Bs/d/wbh7/8HZm3/Ag8P/wMWFv8GucT/A/X//wLo+f8D7P3/Auz9/wLs/f8C7P3/A+v8/wTr/P8E6/z/BO3+/wTt/v8E7f7/
Auz9/wPs/f8E7f7/Auz9/wLs/f8E7f7/A+z9/wLs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTu/v8C9f//AvX//wL0//8D7f7/BO3+/wTt/v8E7f7/A+3+/wTt/v8E7P3/BOr7/wTq+/8E7Pz/
A+3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/Auz9/wLs/f8C6/3/A+/+/wTw+/8E////BmVp/wAAAP8BAAD/BbjA/wP///8C8fz/
A+3+/wTt/v8D7P3/A+3+/wLz//8C9P//A/T//wPt/v8D7P7/A+3+/wLs/f8C7P3/Auz9/wLs/f8D7f3/BO3+/wPt/v8C7P3/
BO3+/wTt/v8D7P3/A+3+/wLs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTu//8E5vf/BcfT/wXF0/8EyNb/
BOr6/wTu//8E7f7/BO3+/wPs/f8E7f7/A+z9/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wLs/f8D7f7/
BO3+/wLs/P8D6Pj/BPn//wd1ff8CExT/Ax0f/wejrv8F1uX/Bcva/wTp+v8E7v//BO7//wTq+/8FzNr/BMnX/wTL2f8E6fr/
A+3+/wLs/f8C7P3/A+3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/A+z9/wPt/v8C7P3/A+3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTr/P8E9v//BcbV/wMCAv8BAAD/AxAQ/wXb6f8E8f//A+v8/wPt/v8E7f7/BO3+/wLs/f8D7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8C7P3/Auz9/wPs/f8C7P3/A+z9/wTt/v8F6vv/BOb1/wbv//8FP0L/
AQAA/wQTFf8G1eX/A/H//wTx//8E2ej/AhER/wEAAP8DDg//Bdfk/wPy//8C6/z/Auz9/wPt/v8E7f7/BO3+/wTt/v8E7f7/
Auz9/wTt/v8E7f7/BO3+/wTt/v8D7f7/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E6/z/BPb//wTG1P8BAQH/
AAAA/wIQEP8F3Or/A/H//wLr/P8C7P3/A+3+/wTt/v8E7f7/A+3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wTt/v8E7f7/
Auz9/wLs/f8C7P3/Auz9/wTt/v8D7f7/Au3+/wPt/f8F9v//BDg9/wAAAP8DCwz/BtTj/wPy//8E8P//BNno/wEOD/8AAAD/
AgwN/wbX5P8C8v//Auv7/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/A+3+/wPs/f8E7f7/
BO3+/wTt/v8E7f7/BO3+/wLs/f8E7f7/BOv8/wT2//8ExtT/AQEC/wAAAP8CEBH/Btzq/wTx//8E7P3/A+z9/wPs/f8D7P3/
BO3+/wLs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/A+3+/wLs/f8C7P3/Auz9/wTt/v8E7f7/A+3+/wLr/P8C6vv/
A/L//wZnbv8CMDP/BUVK/wba6/8D8P//A/D//wTZ6P8BDxD/AAAA/wIMDv8G1+T/A/L//wPr/P8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8E7f7/Auz9/wTt/v8E7v7/BO3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTr/P8E9v//
BMbU/wEBAf8AAAD/AhAQ/wXa5/8E7///BOr7/wPs/f8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPt/v8E7f7/
BO3+/wLs/f8C7P3/Auz9/wLs/f8E7f7/A+3+/wTt/v8D7P3/Auz9/wLs/f8F8///Bfb//wX1//8E7f7/A+n6/wLv//8E1+b/
AQ4P/wAAAP8CDA3/B9fk/wPy//8D6/z/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8E7f7/BO3+/wTt/v8D7f7/
Auz9/wPs/f8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E6/z/BPb//wTG1P8BAQH/AAAA/wIREf8F5Oz/A/z//wP0/v8D7f7/
BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wLs/f8C7P3/A+3+/wTt/v8C7P3/Auz9/wLs/f8C7P3/BO3+/wPt/v8E7f7/
A+z9/wLs/f8C7P3/BOz9/wPr/P8C6/z/Auz9/wLz/v8C+///BOLq/wEPEP8AAAD/AgwN/wbX5P8C8v//Auv7/wPt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPt/v8C7P3/BO3+/wTt/v8E7f7/A+3+/wLs/f8C7P3/Auz9/wTt/v8E7f7/BO3+/wTt/v8D7P3/
BOv8/wT2//8ExtT/AQEB/wAAAP8CDQ3/BbK9/wPBzf8Fw9D/BOv8/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wLs/f8C7P3/
BO3+/wTt/v8E7f7/Auz9/wLs/f8C7P3/Auz9/wTt/v8E7f7/A+3+/wPt/v8C7P3/Auz9/wPs/f8C7P3/Auz9/wLq+/8Dw9D/
BMLP/wWwu/8BDA3/AAAA/wIMDf8F1+T/AvL//wLr+/8C7P3/BO3+/wTt/v8E7f7/A+3+/wPt/v8E7f7/Auz9/wTt/v8E7f7/
A+3+/wPt/v8D7f7/BO3+/wLs/f8D7P3/BO3+/wTt/v8E7f7/A+z9/wTr/P8E9v//BMbV/wECA/8AAgL/AAMD/wECAv8AAAD/
BB4f/wXk9P8B6/z/BOn6/wPq+v8E6vv/BOr7/wTs/f8E7f7/A+z9/wTt/v8E7f7/BO3+/wLs/f8C6/7/Auz9/wPt/f8C7P3/
A+z9/wPt/v8C6/z/Aun6/wLp+/8C6fr/A+n6/wPt/v8E4fD/Axga/wAAAP8BAgL/AAMD/wAAAP8CDQ7/Btfk/wLy//8C6/z/
Auz9/wPt/v8E7f7/BO3+/wLs/f8C7P3/Auz9/wLs/f8D7P3/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E6/z/BPb//wXG0/8BAAD/AAAA/wAAAP8AAgL/AAAA/wQgIf8F8/r/Afr//wL4/v8C+f//Afj//wL5//8D8v//
BOz+/wTt/v8D7f7/A+3+/wTt/v8C7P3/Auz9/wTt/v8D7f7/Auz9/wPt/v8E7P7/AvL+/wH5//8B9///Avj//wH3/v8B+///
BO/2/wMbG/8AAAD/AAIC/wABAf8AAAD/AQoL/wTV5P8C8v//Auv8/wLs/f8D7P3/BO3+/wTt/v8E7f7/Auz9/wLs/f8C7P3/
BO3+/wTt/v8D7f7/BO3+/wLs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BOv8/wT0//8F0N7/AzQ3/wI0OP8DMDP/
AQUF/wAAAP8DFxj/Bq24/wWzvv8Fsbz/BbG9/wWxvv8Frbj/BtPh/wTx//8E7P3/BO3+/wTt/v8E7f7/Auz9/wLs/f8D7P7/
A+z+/wTt/v8E7P3/BPH//wXS4P8Frrj/BLK+/wSxvf8Fsbz/BLO//wartv8DFBX/AAAA/wEHB/8DMzX/ATI0/wM8QP8E3On/
AvD//wLr/P8C7P3/Auz9/wPt/v8D7P3/A+z9/wLs/f8C7P3/Auz9/wTt/v8E7f7/A+3+/wTt/v8C7P3/A+3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO7+/wXy/v8E9///BuLu/wMUFP8AAAD/AAME/wEAAP8BAAD/AQAA/wEAAP8BBAT/
AQAA/waFjv8E/v//BOn6/wTt/v8D7f7/Auz9/wLs/f8C7P3/Auv+/wPs/v8E7f7/BOn6/wT+//8Fgoz/AgAA/wEEBP8BAAD/
AQAA/wEAAP8BAAD/AQQE/wAAAP8DHB3/Bur1/wT2//8E8v7/BO7+/wPs/f8C7P3/Auz9/wLs/f8C7P3/Auz9/wPs/f8C7P3/
A+z9/wPt/v8E7f7/BO3+/wPt/v8D7f7/Auz9/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8D6/v/
A/D//wXb6v8CEBD/AAAA/wABAf8AAAD/AAAA/wAAAP8AAAD/AAQE/wAAAP8FhY7/BP7//wTp+v8E7f7/A+z9/wPt/v8E7f7/
BO3+/wPs/f8D7f7/BO3+/wTp+v8E/v//BYKL/wAAAP8ABAT/AAAA/wAAAP8AAAD/AAAA/wABAf8AAAD/AxgZ/wbj8v8D7v//
BOv8/wTt/v8E7f7/A+3+/wLs/f8C7P3/A+3+/wTt/v8E7f7/BO3+/wTt/v8D7P7/BO3+/wTt/v8D7P3/Auz9/wLs/f8D7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8C7P3/Auv8/wHv//8F4PD/BkZL/wQ2Of8EOj3/BDo8/wQ6PP8EOjz/
BDk8/wQ8P/8ELC7/Bp+q/wP5//8E6vv/BO3+/wTt/v8E7f7/A+3+/wPs/f8D7f7/A+3+/wTt/v8E6vv/BPr//weZpf8GJyj/
Bjc5/wc0Nv8GNDb/BjQ2/wc0Nv8HNTf/Bi8x/whHS/8G5vb/A+7//wPs/f8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/Auz9/wTt/v8E7f7/BO3+/wPs/f8C7P3/A+3+/wTt/v8E7f7/A+z9/wPt/v8E7f7/BO3+/wTt/v8D7f7/
Auz9/wTt/v8D7P3/BO3+/wb1//8F9f//BPX//wT1//8F9f//BPX//wT1//8F9f//Bfb//wXw//8F7f7/BO3+/wTt/v8E7f7/
BO3+/wPs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wPs/v8F8P//BvT//wbz//8G8///BvP//wbz//8G8///BvP//wbz//8F8v//
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E6/3/BOv8/wPr/f8D6/z/
BOv8/wPr/P8D6/3/BOv9/wTr/P8E7P3/A+3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/
BO3+/wTs/f8D7P3/Auz9/wPs/f8D7P3/BOz9/wPs/f8D7P3/BOz9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
A+3+/wLs/f8E7f7/BO3+/wTt/v8D7f7/A+39/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/
BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8D7f7/BO3+/wPs/f8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
A+z9/wPt/v8C7P3/Auz9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/Auz9/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/A+z9/wTt/v8D7f7/
A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
Auz9/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/Auz9/wLs/f8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wLs/f8C7P3/Auz9/wLs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wLs/f8C7P3/A+3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/
A+3+/wTt/v8D7f7/A+3+/wLs/f8C7P3/A+z9/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wPt/v8C7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPs/f8D7P3/A+3+/wLs/f8C7P3/A+z9/wTt/v8D7P3/Auz9/wLs/f8E7f7/Auz9/wLs/f8C7P3/Auz9/wLs/f8E7f7/
BO3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8D7f7/BO3+/wPt/v8C7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8D7f7/BO3+/wPs/f8D7f7/
BO3+/wTt/v8E7f7/A+3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8C7P3/BO3+/wTt/v8D7f7/A+3+/wPt/v8E7f7/
BO3+/wLs/f8D7f7/BO3+/wLs/f8C7P3/Auz9/wLs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8C7P3/Auz9/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8C7P3/A+z9/wPt/v8D7f7/BO3+/wPt/v8C7P3/BO3+/wTt/v8E7f7/
BO3+/wPs/f8C7P3/Auz9/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8C7P3/Auz9/wLs/f8C7P3/
BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8D7f7/
BO3+/wPt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8C7P3/A+z9/wPt/v8E7f7/BO3+/wTt/v8D7P3/
A+3+/wTt/v8E7f7/Auz9/wTt/v8E7f7/BO3+/wLs/f8C7P3/Au3+/wPt/v8D7f7/BO3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPs/f8E7f7/BO3+/wPt/v8C7P3/Auz9/wTt/v8E7f7/A+3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/
BO3+/wPs/f8D7f7/BO3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8D7P3/BO3+/wPt/v8D7f7/
BO3+/wTt/v8E7f7/A+z9/wLs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8D7f7/BO3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/
A+3+/wLs/f8E7f7/BO3+/wPt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wTt/v8D7f3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wPs/f8D7P3/A+3+/wPt/v8E7f7/BO3+/wTt/v8D7P3/A+3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
A+3+/wPt/v8E7f7/BO3+/wTt/v8D7P3/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wLs/f8D7f7/
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAoAAAAMAAAAGAAAAABACAAAAAAAAAkAAAAAAAAAAAAAAAAAAAAAAAABO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wLt/v8E7f7/A+3+/wPt/v8E7f7/A+3+/wPt/v8C7f7/BO3+/wTt/v8D7f7/A+3+/wPt/v8D7f7/BO3+/wPt/v8C7f7/
A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7v7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wPt/v8E7f7/
A+3+/wPs/f8C7P3/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/A+3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wLs/f8D7f7/
BO3+/wTt/v8D7P3/A+z9/wTt/v8E7f7/A+3+/wPt/v8D7P3/A+z9/wPt/v8E7f7/BO3+/wLs/f8C7P3/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/Auz9/wTt/v8D7P3/
A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8C7P3/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wLs/f8D7P3/BO3+/wTt/v8D7f7/Auz9/wPt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8E7f7/Auz9/wPs/f8E7f7/A+3+/wPt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/Auz9/wLs/f8D7P3/BO3+/wTt/v8E7f7/Auz9/wPs/f8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8E7f7/A+3+/wPt/v8E7f7/
BO3+/wTt/v8D7P3/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8D7f7/A+3+/wPs/f8D7P3/
BO3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/Auz9/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/
A+r7/wTq+/8E6/v/BOv7/wTr+/8E6/v/BOv7/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8C7P3/A+3+/wTs/f8C6fr/
Aur6/wPq+/8D6vv/BOr7/wPq+/8E6/v/BO3+/wPs/f8C7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/Auz9/wPs/f8E7f7/
BO3+/wTt/v8E7f7/BO3+/wLs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/A/f//wT4//8F+P//Bfj//wX4//8F+P//
BPj//wTv/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8C7P3/Auz9/wTv/v8D+f//A/j//wT5//8F+f//Bfn//wT5//8E+P//
BO7+/wPs/f8C7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8E7f7/
BO3+/wTt/v8E7f7/A+v7/wPr/P8F3u3/BE9U/wNBRf8DR0z/A0hM/wNITP8DR0v/BEZK/wXP3v8D8///BOv8/wPs/f8E7f7/
BO3+/wTt/v8D6/z/A/T//wbM2v8ER0v/BExP/wRLT/8ES0//BEpP/wNER/8FUlf/Bt7u/wLr/P8C6vv/A+3+/wTt/v8E7f7/
Auz9/wLs/f8E7f7/Auz9/wPs/f8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7P7/BPH9/wT///8F7O3/
AhER/wAAAP8AAQH/AAAA/wAAAP8AAAD/AQAA/wXC0P8E9v//BOv8/wTt/v8E7f7/BO3+/wTt/v8E6vv/BPj//wa8x/8BAAD/
AAEB/wAAAP8AAAD/AAEB/wAAAP8CERH/Buzt/wH///8D8f3/BOz+/wTt/v8D7f7/Auz9/wLs/f8E7f7/A+z9/wPt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTr/P8E9P//BcfU/wd7gv8HeYD/ARAQ/wAAAP8ET1L/BHJ3/wNrcP8DbHL/
A2px/wTW5f8E8v//BOz9/wTt/v8D7f7/BO3+/wTt/v8E7P3/BPP//wXS4f8EZ23/A2pw/wNob/8Db3b/BE5T/wAAAP8BDxD/
BXN7/wR0fP8ExtP/A/T//wTr/P8C7P3/Auz9/wLs/f8D7P3/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTq+v8E/P//BJul/wAAAP8AAwT/AAMD/wEAAP8GtLT/BP///wT7/P8E/v//BP7//wPw/v8D7P7/A+3+/wTt/v8E7f7/
A+z9/wPt/v8E7f7/BOz+/wPw/v8E/v//BP3//wT6/P8E////BrW4/wEAAP8AAwP/AAMD/wAAAP8Gnqj/A/z//wLp+f8C7P3/
BO3+/wTt/v8D7P3/Auz9/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTq+v8E/P//BJ2o/wAAAP8BCgr/
BDw//wQ4PP8Ft8T/A/P//wTn+P8E6fr/BOn6/wPs/f8D7f7/BO3+/wTt/v8E7f7/Auz9/wPs/f8E7f7/A+3+/wPs/f8D6fn/
A+n5/wPn9/8E8///BrrH/wU6Pv8EOj7/AAgJ/wAAAP8Foav/BPz//wPp+v8D7P3/A+3+/wTt/v8E7f7/Auz9/wPt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTq+v8E/P//BJ2n/wAAAP8CDw//B+Dn/wX9//8E7/3/BO3+/wTt/v8D7P3/
BO3+/wTt/v8E7f7/BO3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/A+3+/wTt/v8E7P7/BO79/wX///8F2OH/
AQkK/wAAAP8FoKr/BPz//wTq+/8E7f7/A+3+/wPs/f8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTq+v8E/P//BJ2n/wAAAP8CDg//BtTj/wPw//8E6/z/A+3+/wPs/f8D7P3/BO3+/wTt/v8E7P3/Auv7/wLr/P8D7f7/
BO3+/wTt/v8E7f7/BO3+/wPt/v8D7f7/A+3+/wPt/v8E7f7/BOv8/wTy//8Ezt3/AgkJ/wAAAP8FoKr/BPz//wPp+v8E7f7/
BO3+/wPs/f8C7P3/A+3+/wTt/v8E7f7/BO3+/wPs/f8D7P3/A+3+/wTt/v8E7f7/BO3+/wTq+v8E/P//BJ6o/wAAAP8CEhP/
Btfm/wTy//8E7Pz/BO3+/wTt/v8E7f7/BO3+/wTs/v8E7v7/A/X//wPz//8D7P7/Auz9/wPs/f8D7f7/BO3+/wLs/f8C7P3/
Auz9/wLs/f8E7f7/BOv8/wT0//8E0N//AQ0O/wAAAP8Foav/BPz//wTq+v8E7f7/BO3+/wPs/f8C7P3/Auz9/wPt/v8E7f7/
BO3+/wPt/v8D7f7/A+z9/wTt/v8E7f7/BO3+/wTq+v8E/P//BJym/wAAAP8CDQ7/Btbk/wTz//8E7P3/BO3+/wTt/v8D7f7/
BOv8/wT0//8Fytf/AzE0/wVNUv8E5vf/Au7//wLr/P8D7P3/BO3+/wPs/f8E7f7/A+3+/wLs/f8D7P3/BOv8/wT0//8Ez97/
AQgJ/wAAAP8Fnqj/BPz//wTp+v8E7f7/BO3+/wPs/f8D7f7/Auz9/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTr/P8E9P//BcjW/wV2f/8FhY7/BeLy/wTw//8E7P3/BO3+/wTt/v8E6/z/BOn5/wX8//8Hws3/AAAA/wMbG/8F5fT/
Ae7//wPs/f8E7f7/BO3+/wPt/v8D7f7/A+3+/wLs/f8C7P3/BOz9/wPw//8E3u7/BXuE/wVvd/8FxtP/A/T//wTr/P8E7f7/
BO3+/wPt/v8D7P3/Auz9/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7P7/BPP+/wT///8E/f//
BO7+/wTt/v8E7f7/BO3+/wTt/f8D+P//BOv1/wVDR/8DJCb/AAAA/wMfIf8F4vH/Auz9/wLr/P8D7f7/BO3+/wPt/v8C7P3/
BO3+/wTt/v8C7P3/BO3+/wPs/f8E7/7/BP3//wT///8D8v7/A+v9/wTt/v8E7f7/BO3+/wPs/f8D7P3/A+z9/wPt/v8E7f7/
BO3+/wPt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BOz9/wPp+f8D6fr/BOz9/wTt/v8E7f7/BOz9/wTo+f8Eytj/
BrjG/wIREv8AAAD/AAAA/wMcHf8F9ff/Avj//wPr/f8D7f3/A+z9/wTt/v8E7f7/A+z9/wPs/f8C7P3/A+z9/wTt/v8D7P3/
Auj5/wTp+f8E7P3/BO3+/wPt/v8E7f7/BO3+/wPt/v8C7P3/A+z9/wTt/v8E7f7/BO3+/wPs/f8D7P3/A+z9/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8D7P3/A/b//wXi7v8CERL/AQAA/wAEBP8BAAD/BUhM/wVCRv8DSU3/
BI+Z/wTx//8C6Pj/Auz9/wTt/v8E7f7/Auz9/wLs/f8E7f7/BO3+/wTt/v8D7P3/Auz9/wTt/v8E7f7/A+3+/wTt/v8D7f7/
BO3+/wTt/v8D7f7/Auz9/wPs/f8E7f7/A+3+/wTt/v8E7f7/A+3+/wPt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTu//8D6fr/A9zs/wbM2v8DIyX/ARAR/wAFBf8BAAD/Btzf/wWZnP8AAAD/A1td/wP///8C9fv/Auv9/wLs/f8C7P3/
Auz9/wLs/f8E7f7/BO3+/wTt/v8C7P3/Auz9/wPs/f8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wPs/f8E7f7/
A+3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BOv8/wT0//8G0uD/Ag0O/wIYGf8E0+L/
BeDx/wMcH/8BAAD/B8TS/wXD0P8Ec3r/BXyE/wRvdv8ElZ//A+7//wLo+P8D7f7/A+z9/wLs/f8C7P3/Auz9/wLs/f8C7P3/
A+3+/wPs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wPt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BOv8/wP0//8F0N7/AQEB/wINDv8E3e3/BOz9/wQgIv8BAAD/Br/N/wT7//8E////
BKOm/wAAAP8ESEn/BP///wL2/P8D7P3/Auz9/wLs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wLs/f8C7P3/
A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
A+z9/wPt//8E6Pj/BdDe/wXBz/8DLTD/Ax8h/wazv/8Ez97/BOX1/wPq+/8E8v//BrfE/wNSVv8GcHb/Bpaf/wWmsf8D6/z/
A+r7/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8D7P3/A+z9/wPt/v8D7f7/BO3+/wPt/f8D7f7/A+z9/wPt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/A/j//wXl7/8CEBH/
AgAA/wXS3P8B+///Auv8/wLs/f8D6/7/BO/7/wT///8Ftbn/AAAA/wMzNP8F/f//Avb+/wLs/f8D7P7/Auz9/wPs/f8D7f7/
BO3+/wTt/v8C7P3/Auz9/wPt/v8E7f7/BO3+/wPs/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPt/v8D7f7/
Auz9/wPt/v8E7f7/A+z9/wLq+/8E6/z/BO3+/wPt/v8C7P3/A+v8/wTo+f8Hv8z/B7zI/wTk9f8C6/3/Auz8/wLs/f8C7P7/
A+n6/wPz//8EuMX/Ayot/wVTV/8GucX/Bb7L/wPp+v8C6v3/Auz9/wLs/f8C7P3/BOv8/wTr/P8D7P3/A+3+/wPs/f8D7P3/
BO3+/wLr/v8D7P7/A+3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/A+/+/wL0//8D9P//
BO3+/wTt/v8E7f7/BO3+/wTu/v8E9///BPj//wPu/v8D7P3/BO3+/wPs/v8D7P7/Auz9/wLr/v8E7Pz/Bf///wfDy/8BAAD/
Ah0e/wXt+P8C9f//A+39/wPs/f8C7f3/AvP//wP0//8D7/7/BOz+/wPt/f8C7P3/A+z9/wLs/f8E7f7/A+z9/wPs/f8E7f7/
A+3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/f8E7///BOHx/wTK1/8Ezt3/BOr7/wTu//8E7f7/A+3+/wTt/v8D6vv/
BOv7/wTt/v8E7f7/BO3+/wTt/v8D7f3/Auz9/wPt/v8D6vv/A/X//wbC0P8CEhT/AzM2/wbN2/8E1OT/BOn6/wTu//8E6vv/
BNHg/wPN2/8E5PT/A+7//wLs/f8D7P3/A+z9/wTt/v8E7f7/BO3+/wPt/v8E7f7/A+3+/wLs/f8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTq+v8E/P//BJyn/wEAAP8DFhf/Bdzr/wPx//8D6/z/BO3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/
Auz9/wPs/f8C7P3/A+3+/wTq+v8E7Pz/BsvZ/wIJCf8DDhD/Bdfm/wT3//8E2ej/AhYX/wEAAP8FrLf/A/r//wLp+v8D7f7/
BO3+/wTt/v8E7f7/A+z9/wTt/v8E7f7/BO3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/A+3+/wTq+v8E/P//BJql/wAAAP8CExP/
Bdzr/wPx//8C6/z/A+z9/wTt/v8D7P3/A+3+/wTt/v8E7f7/BO3+/wPs/f8E7f7/Auz9/wLs/f8D7P3/BO3+/wLr/P8C9f//
BdPi/wEICf8DDg//Btfn/wP3//8E2Oj/ARAR/wAAAP8GqrX/A/r//wPp+v8E7f7/BO3+/wTt/v8D7f7/BO3+/wPs/f8E7f7/
BO3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/A+3+/wTq+v8E/P//BJqm/wAAAP8BExT/Bdnn/wTu//8D6/z/A+3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/A+3+/wTt/v8D7P3/Auz9/wLs/f8D7f7/BO3+/wTs/f8C7P3/A+n5/wXS4f8F0+L/BOj5/wLu//8D1+b/
ARES/wAAAP8Gq7X/A/r//wTq+/8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8E7f7/BO3+/wPs/f8C7P3/A+3+/wTt/v8E7f7/
BO3+/wTp+v8E/P//BJql/wAAAP8CFBT/Bert/wP///8D7v3/BOz+/wTt/v8E7f7/BO3+/wPt/v8C7P3/A+z9/wTt/v8D7P3/
Auz9/wLs/f8D7f7/BO3+/wTt/v8C7P3/A+39/wP0//8C8v//Au/8/wL///8E6Ov/ARES/wAAAP8Fq7X/Avr//wLp+v8E7f7/
BO3+/wTt/v8E7f7/A+3+/wPs/f8E7f7/BO3+/wPs/f8D7P3/Auz9/wTt/v8E7f7/A+3+/wPp+v8E/P//BJum/wAAAP8BDQ3/
A1NY/wNWW/8Fy9j/Au///wTo+P8E6fr/BOn6/wPs/f8D7P3/BO3+/wTt/v8D7P3/Auv+/wLs/f8D7P3/A+3+/wPs/f8C6Pn/
Auj5/wLl9v8D7v//BMjW/wNWW/8DU1j/AQsM/wAAAP8Fq7X/Avr//wLp+v8D7f7/BO3+/wPt/v8C7P3/A+z9/wPs/f8E7f7/
A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTp+v8E/P//BJmj/wAAAP8ABAT/AAEB/wEAAP8FyMv/Av///wP7/P8C/f//
Avz//wTv/v8E7f7/A+3+/wTt/v8D7P3/Auz+/wTt/v8C7P3/A+z9/wPv/v8C/P//Avz//wL6/P8C////BcTG/wEAAP8AAgL/
AAMD/wAAAP8EqLP/Avr//wLp+v8D7P3/BO3+/wTt/v8C7P3/Auz9/wPs/f8E7f7/BO3+/wPt/v8D7P3/BO3+/wTt/v8E7f7/
BO3+/wTr/P8E9v//BbvI/wNYXv8EW2H/AQ0N/wABAf8Fb3X/BI+Y/wSIkf8EiJH/BIuU/wXh8f8E8P//BOz9/wTt/v8C7P3/
Auz9/wPs/v8E7P3/BPD//wTg8P8FjJT/BIiR/wSIkP8Ej5n/BW1z/wAAAP8BDxD/A11i/wJZX/8ExNH/AvT//wLq+/8C7P3/
A+z9/wPs/f8C7P3/Auz9/wPt/v8E7f7/BO3+/wPs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7P7/BPH9/wT///8F6+3/
ARER/wAAAP8AAQH/AAAA/wABAf8AAAD/AQYG/wXQ3v8E9P//BOv8/wPs/f8D7f3/A+z+/wLs/v8E6/z/BPT//wTO3f8BBAX/
AAAA/wABAf8AAAD/AAEB/wAAAP8CFxj/BvHz/wT///8E8f3/A+z+/wLs/f8C7P3/Auz9/wPt/v8D7P3/A+3+/wTt/v8E7f7/
A+z9/wLs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/Aur7/wLs/f8E3Oz/BTs//wMqLP8DMjT/AzI0/wMyNP8CMDL/
BDc5/wXX5v8D8v//BOz9/wTt/v8D7f7/A+3+/wPt/v8E7P3/BPP//wXU5P8FMTX/BSwu/wUuMP8FLTD/BS4w/wQlJ/8GPD//
BuHx/wPr/P8E6/z/BO3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/A+3+/wPs/f8E7f7/BO3+/wPs/f8D7f7/BO3+/wTt/v8D7f7/
BO3+/wTt/v8E7f7/A+z9/wPt/v8E7f7/BvD//wTx//8E8f//BfH//wTx//8F8f//BfD//wTt/v8E7f7/BO3+/wTt/v8D7f7/
A+3+/wTt/v8E7f7/A+3+/wTt/v8G7///Be///wXv//8G7///Bu///wXv//8F7///BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/A+3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/
A+z9/wPs/f8E7f7/BOz+/wTt/v8E7P7/BO3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
A+3+/wLt/v8E7f7/A+3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
A+3+/wPs/f8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/A+z9/wTt/v8E7f7/BOz9/wTt/f8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPs/f8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wLs/f8C7P3/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/
A+3+/wLs/f8C7P3/A+z9/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8C7P3/
A+3+/wPt/v8E7f7/A+3+/wPs/f8E7f7/A+z9/wLs/f8C7P3/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
A+3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPs/f8E7f7/A+z9/wPs/f8E7f7/A+z9/wLs/f8E7f7/
Auz9/wLs/f8C7P3/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8D7f7/Auz9/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/Auz9/wPt/v8E7f7/BO3+/wPs/f8D7f7/
BO3+/wTt/v8D7f7/Auz9/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/A+z9/wLs/f8C7P3/BO3+/wTt/v8E7f7/
A+3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wTt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8D7P3/A+z9/wTt/v8E7f7/
BO3+/wPt/v8E7f7/BO3+/wPs/f8E7f7/BO3+/wPs/f8D7f7/A+3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
A+3+/wTt/v8E7f7/Auz9/wPs/f8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO39/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/
A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/
BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8D7P3/AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
KAAAACAAAABAAAAAAQAgAAAAAAAAEAAAAAAAAAAAAAAAAAAAAAAAAATt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wPt/v8E7f7/
A+3+/wPt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPs/f8D7f7/BO3+/wPt/v8D7f7/BO3+/wPt/v8D7f7/
A+z9/wTt/v8D7f7/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPs/f8D7f7/A+3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wTt/v8D7f7/A+z9/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/Auz9/wLs/f8E7f7/BO3+/wLs/f8E7f7/BO3+/wPt/v8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8D7P3/BOz9/wTs/f8E7P3/A+z9/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wPs/f8D7P3/BOz9/wTs/f8E7P3/
BO3+/wPt/v8D7f7/A+3+/wTt/v8D7f7/A+z9/wTt/v8E7f7/BO3+/wPs/f8D7f7/BO3+/wTt/v8E6/z/A+r6/wPx//8F9P//
BfX//wX1//8E8///BO3+/wTt/v8E7f7/BO3+/wPs/f8D7P3/A/P//wP2//8E9v//BfT//wTy//8E6vr/Aur7/wTt/v8E7f7/
BO3+/wTt/v8C7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BOv9/wP4//8E7vH/Az9D/wEmKf8CJSf/ARga/wNTWf8E9P//
A+v8/wTt/v8E7f7/A+z9/wTz//8EUVb/Ahsd/wInKf8CKCv/BEJF/wXv8v8C+P//BOv9/wTt/v8C7P3/A+3+/wPs/f8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTs/f8E8v//BcbU/waTnf8BCAj/ARob/wJER/8CMjX/A2du/wTz//8E7P3/BO3+/wTt/v8E7P3/
BfL//wRjaf8BMTT/AkJG/wEZG/8BCAj/BI+Z/wPE0v8E8v//A+v8/wLs/f8D7P3/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BOn6/wT+//8DaG7/AAAA/wEAAP8EeHr/Bf///wX4+/8E+P//A+z+/wTt/v8E7f7/A+z9/wTt/v8D7P7/A/j//wT4+/8E////
BXp8/wEAAP8AAAD/BGpw/wT+//8C6Pn/BO3+/wPt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E6fr/BP7//wJnbv8BAAD/
BrK+/wTZ6P8E7P3/A+n6/wTr/P8E7P3/BOn5/wTs/f8E7f7/BO3+/wTt/v8D6/v/A+n6/wTs/f8F2+r/Ba+7/wAAAP8DanH/
BP7//wTp+v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTp+v8E////Amdt/wEAAP8F5u7/BPf//wPq/P8D7f7/
BOz9/wTt/P8C/v//A/H+/wPs/v8E7f7/A+3+/wPs/f8D7P3/BOv8/wT4//8E4ur/AQAA/wNqcP8E////BOn6/wTt/v8C7P3/
A+3+/wTt/v8E7f7/A+z9/wPt/v8E7f7/BOn6/wT///8DZWv/AQAA/wXa6f8E8f//BOz9/wTq+/8E9P//BObt/wRtdP8Ex9b/
AvP//wPr/P8D7f7/A+3+/wLs/f8D6/z/BPL//wTW5f8BAAD/A2dt/wT///8E6fr/A+3+/wPs/f8D7P3/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7P3/BPP//wXC0P8Foaz/BOj4/wTv//8E6/3/BPT//wTo9P8FmqX/AQAA/wSkr/8C+f//BOr7/wTt/v8D7P3/
A+3+/wLs/f8D7///BOb2/wWbpv8EwM7/A/P//wTs/f8E7f7/A+z9/wLs/f8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7P7/
BPX//wP7//8E7v7/BOz9/wTp+v8E5fX/BYuV/wEAAP8BAAD/BbO2/wP+//8D5vf/BO3+/wPt/v8D7f7/Auz9/wPs/v8D7v7/
A/z//wT1//8E7P7/BO3+/wTt/v8C7P3/A+z9/wTt/v8E7f7/A+z9/wPs/f8E7f7/BO3+/wTt/v8E6/z/BOr6/wTs/v8D6/v/
BP///wRWV/8AAAD/AQsL/wVudf8DIiX/A6Kl/wP///8C6Pn/A+3+/wLs/f8D7f7/BO3+/wPs/f8C6fn/BOv8/wTt/v8E7f7/
BO3+/wPt/v8C7P3/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7P3/BPH//wTc6/8DPED/BJCa/wOCjP8BAAD/
BtLU/wNdYf8EaXH/A7G9/wLu//8C7P3/Auz9/wLs/f8D7P3/A+z9/wPs/f8D7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/
A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTs/f8D8v//BNvq/wMvMf8DkZv/BKCr/wM4PP8Ezdv/Bf///wNhYf8DHB//
BfT//wPo+f8D6fr/A+3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/A+z9/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
A+3+/wTt/v8E7P3/BOz8/wTs/v8D6/r/BP///wNHSf8EMzT/BP///wLr+v8D6fr/Beb2/wWqtf8CAQL/BcrJ/wP///8D5/n/
A+39/wPt/v8E6/z/Auv8/wLs/f8E7f7/BO3+/wPs/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8D7f7/BO3+/wPw//8D8///
BO3+/wPs/f8D7f7/BdPi/wXQ3/8C7P3/Auz9/wLq/P8D9v//A9jj/wRnbv8Fa3L/BKix/wL5//8C6/v/Auz9/wTz//8E8P7/
A+z+/wPt/f8D7P7/A+z+/wPt/v8E7f7/A+z9/wPt/v8E7f7/BO3+/wTt/v8E7///BN3t/wPS4P8E6/z/BO7//wTs/f8D8///
BPT//wTs/v8E7f7/A+3+/wLq/P8D7fv/Bf///wMvMP8DS1D/Ber7/wPo+f8D7P3/A9Pi/wPf7/8D7v//Auz9/wPs/f8E7f7/
A+3+/wTt/v8D7P3/A+3+/wTt/v8E7f7/BOn6/wT+//8DZ27/AgYG/wTf7v8D8P//BOz9/wPr/P8E6/z/BO3+/wTt/v8D7f7/
Auz9/wLr/P8D5fb/BPj//wSJk/8CAAD/BeDw/wTj8/8BBQX/BHN6/wP+//8D6fn/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8D6fr/BP///wJiaf8BAAD/Befx/wP0//8D6/z/BO3+/wTt/v8E7f7/A+3+/wPt/v8C7P3/A+z9/wTr/P8C9f//
BMnX/wSNl/8E7vz/A+fy/wAAAP8EbnX/BP///wTp+v8E7f7/BO3+/wPt/v8E7f7/A+3+/wLs/f8D7f7/BO3+/wTp+v8E/v//
AmVt/wECAf8Ew8//A+Hw/wPq+/8E6fr/BOv7/wLs/f8D7f7/A+z+/wLs/f8D7P3/BO3+/wLo+f8D7vr/A/v//wLh8P8Dwc//
AAEB/wNxeP8D/v//A+n6/wTt/v8E7f7/A+z9/wTt/v8D7f7/A+3+/wPt/v8E7f7/BOn6/wT+//8DZm3/AAAA/wEAAP8EjY7/
A////wP7+/8D+f//BOz+/wTt/v8D7P7/Auz+/wPt/f8D7P3/Avn//wL4+/8D////BImK/wEAAP8AAAD/A3F4/wL9//8C6Pn/
BO3+/wLs/f8C7P3/A+3+/wPt/v8D7f7/BO3+/wTt/v8E7Pz/BPP//wS6x/8Ef4j/AQUF/wIqLP8CW2H/AkhN/wR/h/8E9f//
BOv8/wPs/f8C7P3/A+v8/wT0//8Dfof/AklN/wJbYf8BKCv/AQgI/wOBif8Dvsv/AvL//wLq+/8D7P3/Auz9/wPs/f8E7f7/
A+z9/wPs/f8E7f7/BO3+/wTt/v8E6/3/A/n//wTv8P8DNDf/ARcY/wIWFv8BBwb/A1JX/wT4//8E6/v/A+3+/wPs/f8E6/v/
BPf//wRPVP8DBAT/AxMU/wITFf8ENTf/BfP0/wT4//8E6/3/A+39/wTt/v8E7f7/A+3+/wTt/v8E7f7/A+3+/wTt/v8D7f7/
BO3+/wTt/v8D6vv/BOn6/wXr+/8E7f3/BO///wTv//8F7v//BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/Be3+/wXt/v8F7f7/
Bez8/wXp+v8E6fr/BOv8/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/A+3+/wPt/v8E7f7/
A+7//wTu//8E7v//BO7//wTu//8E7f7/BO3+/wTt/v8E7f7/A+3+/wTt/v8E7v//A+7//wPu//8D7v//BO7//wTt/v8E7f7/
BO3+/wPs/f8E7f7/BO3+/wTt/v8E7f7/A+3+/wLs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f3/BOz9/wTs/f8E7P3/
BO3+/wPt/v8E7f7/BO3+/wPt/v8D7P3/A+3+/wTt/v8E7P3/BOz9/wTs/f8E7f3/BO3+/wTt/v8E7f7/A+z9/wPs/f8E7f7/
A+z9/wPt/v8C7P3/Auz9/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wPs/f8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPs/f8E7f7/BO3+/wPt/v8E7f7/BO3+/wLs/f8E7f7/A+3+/wTt/v8D7f7/A+3+/wPs/f8C7P3/
BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8D7P3/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8D7f7/A+3+/wPt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAACgAAAAYAAAAMAAAAAEAIAAAAAAAAAkAAAAAAAAAAAAAAAAAAAAAAAAE7f7/BO3+/wTt/v8E7f7/
BO3+/wTt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wPt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/
BO3+/wPt/v8E7f7/A+z9/wTt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E6vr/BOn6/wTp+v8E6/z/
A+3+/wTt/v8D7f7/A+3+/wTr/P8E6fr/BOr6/wTq+/8E7f7/A+3+/wLs/f8E7f7/A+3+/wPt/v8E7f7/A+3+/wTt/v8E7f7/
BOz9/wTr+/8E+///BP///wT///8E9///BOz+/wTt/v8E7f7/A+v9/wP3//8D////BP///wT7//8D6/v/A+z9/wPt/v8E7f7/
A+z9/wPt/v8E7f7/BO3+/wPt/v8E7P7/BPH//wTy+f8Dn6r/A46Y/wOEjv8EtcH/BPT//wTr/P8E6/z/A/P//wS0wf8Dho//
A4+Z/wShrP8E8/n/AvD//wTs/v8D7f7/A+z9/wPt/v8E7f7/BO3+/wTs/f8E7///BOX2/wWmsf8BDA3/ASEj/wEdHv8De4T/
BPv//wTq+v8E6vv/BPv//wR4gP8BHB3/ASEj/wEMDP8EpK//A+X1/wPu//8C7Pz/A+z9/wTt/v8E7f7/BO3+/wTr/P8E9///
BL/N/wEAAP8CJSj/Bdbd/wT///8D8v3/BOr7/wTr/P8D7f7/BOz+/wPx/f8E////Bdfe/wIlKP8BAAD/BMHO/wP2//8E6/v/
A+z9/wTt/v8E7f7/BO3+/wTr/P8E+P//A73K/wINDv8F2ur/BPH//wPq+/8E6fv/A/b9/wP1//8E6/7/BO3+/wPs/f8D6vv/
BPL//wXX5/8BCwz/BL/M/wT3//8D6/v/A+3+/wTt/v8E7f7/A+3+/wTr/P8E+P//BLzJ/wIJCf8F2ur/BPP//wTm+P8E/P//
BLq//wO4x/8C8///A+v8/wPs/f8C6/z/A/P//wTX5/8CBwf/BL7L/wT4//8D6vv/Auz9/wTt/v8E7f7/BO3+/wTs/f8E8P//
BOHx/wS1wv8E6fn/BOn7/wT6//8F19z/Ah0i/wOAf/8D////BOb4/wPt/v8D7P3/A+7//wTn9/8Esr7/BOHx/wTw//8E7P3/
Auz9/wPt/v8E7f7/A+3+/wTt/v8E7P7/BO/+/wP5//8E6vv/BP///wSwsv8CGR3/AQwM/wRcYv8D4uj/A/X//wPp+/8D7f7/
A+z+/wPu/v8D+f//BO/+/wTs/v8E7f7/Auz9/wPt/v8D7f7/BO3+/wTt/v8E7f7/BOz9/wTo+f8E9///A56p/wRzev8CNjr/
BGRp/wR4f/8DaHH/A+Ts/wL0//8C6fv/A+3+/wPs/f8D6vr/BOz9/wTt/v8E7f7/BO3+/wTt/v8D7f7/BO3+/wTt/v8E7f7/
BO3+/wTp+v8E+P//BJmj/wNpcP8EdX3/BJmk/wT///8EYmT/BG93/wPo8/8D8v//A+r8/wTt/v8E7Pz/A+z9/wPt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wPt/v8D7P7/BO7+/wPz//8E6fv/A////wSanP8EjpL/Av///wLj9f8E////A2Bk/wRudv8D7fz/
AvD+/wLs/f8E8v//A+3+/wPs/v8D7P7/A+z+/wTt/v8D7f7/BO3+/wTt/v8E7v//BOj4/wPW5f8E7Pz/A+n8/wT1/P8E9/3/
BOn7/wPt/v8C6Pn/BP3//wRgZ/8EbXT/A/H//wPp+v8D1+b/A+n5/wLt/v8D7P3/A+3+/wTt/v8D7f7/BO3+/wTr/P8E+P//
BL3K/wIVFv8E3ez/A/H//wPp+v8E6/v/BO3+/wPt/v8C7P3/A+v8/wT4//8EYmn/BHR9/wTu//8CFRb/BMPR/wP2//8E6/z/
BO3+/wTt/v8D7f7/A+3+/wTr/P8E+P//A7rI/wEMDf8E4e7/A/D//wTp+v8E7Pz/A+3+/wPt/v8C7P3/BOz9/wPv//8D2+v/
A+Hx/wPi7v8BDg//BMHP/wP3//8E6/z/BO3+/wPt/v8D7f7/A+3+/wTr+/8E9///BL7M/wAAAP8CNDf/BOPm/wP///8E9P3/
BOz+/wPt/v8C7P3/A+z9/wPy/f8C////A+Pl/wIyNf8BAQH/A8TS/wL1//8E6/z/Auz9/wPt/v8D7f7/BO3+/wTs/f8E7///
BOLy/wOYov8BDAz/Ai4w/wEpLP8EiZL/BPr//wPp+v8D6fr/BPr//wSIkv8CKSv/Aiwu/wEODv8Em6X/A+Pz/wLu//8D7P3/
A+z9/wTt/v8D7P3/BO3+/wTt/v8E7P3/A/H//wTz+P8ElZ7/A3+I/wN1ff8Esb3/BPX//wTr/P8E6/z/BPX//wWvvP8Ec3r/
BHyF/wWUnf8F9fn/BPH//wTs/f8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+z9/wTr+/8E/P//BP///wT///8E9///
BOz+/wTt/v8E7f7/BOv+/wT3//8E////BP///wT8//8E6/v/BOz9/wPt/v8E7f7/BO3+/wTt/v8D7P3/A+z9/wTt/v8E7f7/
BO3+/wTt/v8E6fr/BOn6/wTp+v8E6/z/A+3+/wTt/v8D7f7/A+3+/wTr/P8E6fr/BOn6/wTp+v8E7f7/BO3+/wPs/f8D7f7/
A+3+/wPt/v8C7P3/A+z9/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/
BO3+/wPt/v8E7f7/A+z9/wTt/v8E7f7/BO3+/wPt/v8D7f7/A+3+/wTt/v8E7f7/BO3+/wTt/v8D7f7/A+3+/wPt/v8E7f7/
BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/BO3+/wTt/v8E7f7/A+3+/wTt/v8E7f7/BO3+/wPt/v8AAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAoAAAAEAAAACAAAAABACAAAAAAAAAEAAAAAAAAAAAAAAAAAAAAAAAAA+3+/wTt/v8E7f7/BO3+/wTs/f8E7P3/
BO3+/wTt/v8E7f7/BO3+/wTs/f8E7P3/BO3+/wTt/v8E7f7/A+3+/wPt/v8E7f7/BO3+/wTs/f8E7v//BPH//wTu/v8E7f7/
BO3+/wTu/v8E8f//BO7//wTr/P8D7P3/A+3+/wPt/v8E7f7/A+3+/wTt/v8E9P//BOr6/wTe7v8E6Pj/BO7//wPt/v8D6Pj/
BN7u/wTr+/8D9P//A+z+/wTt/v8D7f7/BO3+/wTs/f8E8v//BL7L/wIqLP8CPED/A625/wT0//8E9v//BKy4/wI8QP8CKy3/
A73K/wPy//8D6/z/A+3+/wTt/v8E7P3/BPX//wI1Of8DbHT/BPD//wPp9/8E9P7/BOz+/wPp+f8E8P//A2xz/wI1Of8E9f//
A+v8/wPt/v8E7f7/BOz9/wTx//8DR0r/BNre/wP5//8E7vL/A8nW/wPv//8D6/z/A/b//wTZ3f8CRkn/BPH//wPs/f8D7P3/
BO3+/wTt/v8E7v//BM7d/wTp9v8E9/7/A2Vt/wNOUv8D////A+n5/wPt/v8D5PT/BM3c/wTu//8D7P3/A+z9/wPt/v8E7f7/
BOz9/wT0//8E5/f/A4iR/wIxNP8EZGv/A6Or/wP7//8D6fv/A+7+/wPz//8E7f7/BO3+/wPt/v8E7f7/BO3+/wTs/f8E8f//
BOf3/wR+h/8Eh5D/A/D9/wR/if8EoKn/A/3//wPs/P8D7v7/A+z+/wPt/v8E7f7/BO3+/wTt/v8E7f7/A9zs/wPu/P8E5uz/
BOHp/wP0//8D8/r/BHqB/wOirv8D7f7/A93t/wPt/v8D7P7/BO3+/wPs/f8E7f7/BPD//wJRVf8E3eL/A/X//wTv+/8D6vz/
Au78/wPw9/8Ei5b/BMvO/wJaXv8E8P//BOz9/wTt/v8D7P3/BOz9/wT0//8BNTn/AnmB/wT2//8E6vv/A+3+/wPr/f8D6/v/
A////wJ4f/8BOj7/A/b//wPr/P8D7P3/A+3+/wTs/f8E8///A7bD/wInKf8CQET/BLK//wP1//8D9f//BLG+/wM9Qf8CJij/
BLnG/wPy//8D6/z/A+3+/wPt/v8E7f7/BO3+/wT1//8E5vX/BNjn/wTm9/8E7v//BO7//wTm9v8E1+b/BOb1/wT1//8E7f7/
BO3+/wTt/v8C7P3/BO3+/wTt/v8E6/z/BO///wTy//8D7v7/BO3+/wTt/v8E7/7/BPL//wTv//8E6/z/A+3+/wPt/v8D7f7/
A+3+/wTt/v8E7f7/BO3+/wTs/f8D7P3/BO3+/wTt/v8E7f7/BO3+/wTs/f8E7P3/BO3+/wTt/v8E7f7/BO3+/wAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA=
"""

if __name__ == "__main__":
    sys.exit(main())
