"""Generate a linear Word script from the event-producer workbook and cue lists."""
import argparse
import json
from datetime import date, datetime, time
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl import load_workbook


def unique(items):
    result = {}
    for key, value in items:
        if key in result:
            raise ValueError(f"Повтор кода в сценарии: {key}")
        result[key] = value
    return result


def stamp(day, clock):
    if isinstance(day, str):
        day = date.fromisoformat(day)
    if isinstance(clock, str):
        clock = time.fromisoformat(clock)
    if not isinstance(day, date) or not isinstance(clock, time) or clock.tzinfo:
        raise ValueError("Нужны дата и местное время")
    return datetime.combine(day, clock)


def schedule(book):
    sheet = book["Тайминг"]
    rows = sheet.iter_rows(min_row=3, values_only=True)
    header = next(rows)
    fields = ("Код блока", "Дата", "Начало", "Дата окончания", "Окончание",
              "Площадка / зона", "Блок", "Статус")
    positions = [header.index(field) for field in fields]
    found = set()
    events = []
    for number, row in enumerate(rows, 4):
        code, day, start, until, end, zone, name, status = (row[j] for j in positions)
        if status in ("Отменено", "Не требуется"):
            continue
        if not any((code, day, start, until, end, zone, name, status)):
            continue
        if not all(isinstance(x, str) and x.strip() for x in (code, name, zone)):
            raise ValueError(f"Тайминг, строка {number}: проверьте код, название и зону")
        code = code.strip()
        if code.casefold() in found:
            raise ValueError(f"Повтор кода в тайминге: {code}")
        found.add(code.casefold())
        first, last = stamp(day, start), stamp(until or day, end)
        if last <= first:
            raise ValueError(f"{code}: проверьте время и дату окончания")
        events.append((zone.strip(), first, last, code, name.strip()))
    if not events:
        raise ValueError("В тайминге нет действующих блоков")
    events.sort(key=lambda e: (e[0].casefold(), e[1]))
    for a, b in zip(events, events[1:]):
        if a[0].casefold() == b[0].casefold() and b[1] < a[2]:
            raise ValueError(f"Пересечение в зоне {a[0]}: {a[3]} и {b[3]}")
    return events


def add_line(doc, code, line):
    if (not isinstance(line, list) or len(line) < 2
            or not all(isinstance(x, str) and x.strip() for x in line)):
        raise ValueError(f"{code}: проверьте строку сценария")
    kind = line[0].strip().upper()
    if len(line) != (3 if kind == "РЕПЛИКА" else 2):
        raise ValueError(f"{code}: неверное число полей для {kind}")
    if kind == "РЕПЛИКА":
        label = doc.add_paragraph()
        label.paragraph_format.keep_with_next = True
        label.paragraph_format.space_after = Pt(1)
        label.add_run(line[1].upper()).bold = True
        doc.add_paragraph(line[2])
    elif kind == "РЕМАРКА":
        doc.add_paragraph().add_run(line[1]).italic = True
    else:
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(kind).bold = True
        p.add_run(" — " + line[1])
        p.paragraph_format.keep_together = True


def generate(workbook, cues, version, output):
    book = load_workbook(workbook, read_only=True, data_only=True)
    try:
        events = schedule(book)
        title, tz = (book["Обзор"][addr].value for addr in ("B4", "B19"))
    finally:
        book.close()
    if not title or not tz or not version.strip():
        raise ValueError("Укажите название мероприятия, часовой пояс и версию")
    lines = json.loads(cues.read_text(encoding="utf-8-sig"), object_pairs_hook=unique)
    if not isinstance(lines, dict):
        raise ValueError("Нужны списки команд по кодам блоков")
    mismatch = set(lines) ^ {event[3] for event in events}
    if mismatch:
        raise ValueError("Сверьте коды двух файлов: " + ", ".join(sorted(mismatch)))

    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Inches(8.5), Inches(11)
    section.left_margin = section.right_margin = Inches(1)
    section.top_margin = section.bottom_margin = Inches(1)
    for style, size in (("Normal", 12), ("Title", 18), ("Heading 1", 15), ("List Bullet", 12)):
        s = doc.styles[style]
        s.font.name = "Times New Roman"
        s.font.size = Pt(size)
        s.font.color.rgb = RGBColor(0, 0, 0)
        for fonts in s.element.xpath("./w:rPr/w:rFonts"):
            for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
                fonts.attrib.pop(qn("w:" + attr), None)
        for border in s.element.xpath("./w:pPr/w:pBdr"):
            border.getparent().remove(border)
        s.paragraph_format.line_spacing = 1.1
        s.paragraph_format.space_before = Pt(12 if style == "Heading 1" else 0)
        s.paragraph_format.space_after = Pt(6)
    doc.add_paragraph("Режиссёрский сценарий", "Title")
    doc.add_paragraph(f"{title}. {version}")
    previous = None
    for zone, start, end, code, name in events:
        group = (zone, start.date())
        if group != previous:
            p = doc.add_paragraph(f"{zone}, {start:%d.%m.%Y}, {tz}")
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.page_break_before = previous is not None
            previous = group
        fmt = "%H:%M:%S" if start.second or end.second else "%H:%M"
        interval = start.strftime(fmt) + "–" + end.strftime(fmt)
        if start.date() != end.date():
            interval += f" (до {end:%d.%m.%Y})"
        h = doc.add_heading(f"{interval} | {name.upper()}", level=1)
        h.add_run(f"   [{code}]").font.size = Pt(10)
        if not isinstance(lines[code], list) or not lines[code]:
            raise ValueError(f"{code}: пустой эпизод")
        for line in lines[code]:
            add_line(doc, code, line)
    with output.open("xb") as stream:
        doc.save(stream)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path)
    parser.add_argument("cues", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--version", required=True)
    args = parser.parse_args()
    try:
        generate(args.workbook, args.cues, args.version, args.output)
    except (ValueError, KeyError, OSError) as exc:
        parser.error(str(exc))
