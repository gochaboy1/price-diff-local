"""Сравнить прайсы XLSX по артикулу и сохранить автономный HTML-отчёт."""
import argparse
from collections import Counter, defaultdict
from decimal import Decimal
from html import escape
from pathlib import Path
import re
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import DEFUSEDXML, load_workbook
from openpyxl.utils.exceptions import InvalidFileException


def price(value):
    text = str(value).strip().replace("\xa0", " ").replace("\u202f", " ")
    if not re.fullmatch(r"(?:[0-9]+|[0-9]{1,3}(?: [0-9]{3})+)(?:[.,][0-9]{1,2})?", text):
        return None
    amount = Decimal(text.replace(" ", "").replace(",", "."))
    return amount if amount < 10**12 else None


def read_list(path):
    if not DEFUSEDXML:
        raise ValueError("Для чтения прайсов установите и включите defusedxml")
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Нужен файл с расширением .xlsx")
    book = load_workbook(path, read_only=True, keep_links=False)
    try:
        if not book.worksheets:
            raise ValueError("В книге нет листов с данными")
        sheet = book.worksheets[0]
        sheet.reset_dimensions()
        rows = sheet.iter_rows(max_col=3)
        header = [str(c.value).strip().lower() for c in next(rows, ())]
        if header not in (["артикул", "наименование", "цена"], ["sku", "name", "price"]):
            raise ValueError(f"{path.name} — проверьте заголовки в A1:C1")
        items = defaultdict(list)
        for index, row in enumerate(rows, start=2):
            if all(c.value is None for c in row):
                continue
            sku, label, raw = ["[формула]" if c.data_type == "f" else c.value for c in row]
            if row[0].data_type in ("f", "e") or not isinstance(sku, (str, int)) or isinstance(sku, bool):
                sku = ""
            key = str(sku).strip()
            items[key].append((index, str(label or "").strip(), raw, price(raw)))
        return items
    finally:
        book.close()


def compare(old, new):
    result, issues = [], []
    for key in sorted(set(old) | set(new)):
        previous, current = old.get(key, []), new.get(key, [])
        invalid = False
        for source, group in [("Старый", previous), ("Новый", current)]:
            for line, name, raw, value in group:
                defects = []
                if not key:
                    defects.append("Проверьте артикул")
                elif len(group) > 1:
                    defects.append("Дубль артикула")
                if value is None:
                    defects.append("Проверьте цену")
                if defects:
                    invalid = True
                    issues.append([key, name, source, line, str(raw) if raw is not None else "", ". ".join(defects)])
        if invalid:
            continue
        if (not previous and "" in old) or (not current and "" in new):
            source = "Новый" if current else "Старый"
            line, name, raw, _ = (current or previous)[0]
            issues.append([key, name, source, line, str(raw), "В другом прайсе есть строки без артикула"])
            continue
        before = previous[0][3] if previous else None
        after = current[0][3] if current else None
        result.append([key, (current or previous)[0][1], before, after])
    return {"rows": result, "issues": issues}


STYLE = """
*{box-sizing:border-box}
body{margin:0;background:#f4f6f8;color:#1b3542;font:15px/1.45 system-ui,sans-serif;font-variant-numeric:tabular-nums}
main{max-width:1170px;margin:auto;padding:42px 28px}
header{border-top:5px solid #168477;padding-top:21px}
h1,h2,p{margin:0}
h1{font-size:clamp(26px,3.2vw,39px);line-height:1.2;letter-spacing:-.04em}
h2{font-size:21px;letter-spacing:-.02em;margin:30px 0 12px}
p{margin-top:8px;color:#546879;font-size:14px}
dl{display:grid;grid-template-columns:repeat(6,1fr);background:#143949;color:#f6fcff;border-radius:13px;padding:20px 0;margin:25px 0}
dl div{padding:0 19px;border-left:1px solid #44606e}
dl div:first-child{border:0}
dt{font-size:13px;color:#d3e2ec}
dd{margin:4px 0 0;font-size:30px;font-weight:650;line-height:1.2}
dl div:first-child dd{color:#8ce1c8}
.box{overflow-x:auto;border:1px solid #d8e3ea;border-radius:12px;background:white}
table{border-collapse:collapse;width:100%;font-size:14px;white-space:nowrap}
th,td{padding:12px 16px;text-align:left}
th{background:#e6eef3;color:#385467;font-size:13px;font-weight:600}
td{border-top:1px solid #e8eef2}
td:first-child{font:13px ui-monospace,monospace;color:#435f71}
td:nth-child(-n+2),.issues td:nth-child(n+5){white-space:normal;overflow-wrap:anywhere;min-width:95px;max-width:350px}
td:nth-child(2){min-width:195px}
tr:hover td{background:#f1f8fa}
.prices :is(td,th):nth-child(n+3):not(:last-child),.issues :is(td,th):nth-child(4){text-align:right}
span{display:inline-block;padding:3px 10px;border-radius:6px;background:#eef2f6;color:#536373;font-size:13px;font-weight:550}
.up{color:#993613;background:#ffeadf}
.down{color:#01604c;background:#ddf6ec}
.added{color:#21599d;background:#e6f1ff}
.removed{color:#654297;background:#f1eafa}
.issues td:last-child{color:#864718;background:#fff5e2}
@media(max-width:900px){dl{grid-template-columns:repeat(3,1fr);row-gap:20px}dl div:nth-child(4){border:0}}
@media(max-width:550px){main{padding:24px 12px}dl{grid-template-columns:1fr 1fr}dl div{border:0}th,td{padding:10px}}
@media print{body{background:white}main{padding:0}table,th,td{font-size:10px;padding:5px}tr{break-inside:avoid}
dl,dt,dl div:first-child dd{color:black}dl{grid-template-columns:repeat(6,1fr)}dl div{padding:0 6px}.box{overflow:visible}}
"""


def number(amount, digits=2, signed=False):
    if amount is None:
        return "—"
    prefix = "+" if signed and amount > 0 else ""
    text = f"{amount:,.{digits}f}".replace(",", "\u00a0").replace(".", ",")
    return prefix + text


def changes(before, after):
    if before is None:
        return "added", "Добавлен", "—", "—"
    if after is None:
        return "removed", "Убран", "—", "—"
    delta = after - before
    rate = number(delta * 100 / before, 2, True) + " %" if before else "—"
    if delta > 0:
        kind, label = "up", "Подорожал"
    elif delta < 0:
        kind, label = "down", "Подешевел"
    else:
        kind, label = "same", "Без изменений"
    return kind, label, number(delta, signed=True), rate


def table(css, headings, lines):
    if not lines:
        return "<p>Нет строк для отображения.</p>"
    headers = "".join(f'<th scope="col">{heading}</th>' for heading in headings)
    return (f'<div class="box"><table class="{css}"><thead><tr>{headers}</tr></thead>'
            f'<tbody>{"".join(lines)}</tbody></table></div>')


def render(data):
    counts = Counter()
    rows = []
    for sku, name, before, after in data["rows"]:
        kind, status, delta, rate = changes(before, after)
        counts[kind] += 1
        rows.append(
            f"<tr><td>{escape(sku)}</td><td>{escape(name)}</td>"
            f"<td>{number(before)}</td><td>{number(after)}</td>"
            f"<td>{delta}</td><td>{rate}</td>"
            f'<td><span class="{kind}">{status}</span></td></tr>'
        )
    issues = []
    for issue in data["issues"]:
        cells = "".join(f"<td>{escape(str(value)) or '—'}</td>" for value in issue)
        issues.append(f"<tr>{cells}</tr>")
    totals = [
        ("В отчёте", len(rows)), ("Подорожали", counts["up"]),
        ("Подешевели", counts["down"]), ("Без изменений", counts["same"]),
        ("Добавлены", counts["added"]), ("Убраны", counts["removed"]),
    ]
    summary = "".join(f"<div><dt>{label}</dt><dd>{count}</dd></div>" for label, count in totals)
    prices = table("prices", ["Артикул", "Наименование", "Было, ₽", "Стало, ₽",
                              "Разница, ₽", "Изменение", "Статус"], rows)
    review = table("issues", ["Артикул", "Наименование", "Прайс", "Строка",
                              "Цена в файле", "Что проверить"], issues)
    note = ("Исправьте отмеченные строки в исходных файлах и повторите сверку. "
            "Все цены спорного артикула исключены из отчёта." if issues else "Ошибок в данных не найдено.")
    return f"""<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'">
<title>Сравнение цен поставщика</title>
<style>{STYLE}</style>
</head>
<body><main>
<header><h1>Сравнение цен поставщика</h1>
<p>Сводка по артикулам. Позиции, требующие проверки, показаны отдельно.</p></header>
<dl>{summary}</dl>
<section><h2>Цены по артикулам</h2>{prices}
<p>Изменение рассчитано от старой цены. Прочерк означает, что данных для расчёта нет или старая цена равна нулю.</p>
</section>
<section><h2>Строки для проверки ({len(issues)})</h2>{review if issues else ""}
<p>{note}</p></section>
</main></body></html>
"""


def write_report(old, new, output):
    if output.suffix.lower() != ".html" or output.exists():
        raise ValueError("Укажите новое имя файла с расширением .html")
    html = render(compare(read_list(old), read_list(new)))
    with output.open("x", encoding="utf-8", newline="\n") as file:
        file.write(html)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("old", type=Path, help="старый прайс XLSX")
    parser.add_argument("new", type=Path, help="новый прайс XLSX")
    parser.add_argument("output", type=Path, help="новый файл HTML")
    args = parser.parse_args()
    try:
        write_report(args.old, args.new, args.output)
    except (OSError, ValueError, BadZipFile, InvalidFileException, ParseError, KeyError) as error:
        parser.error(str(error))
