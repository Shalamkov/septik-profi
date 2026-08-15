# -*- coding: utf-8 -*-
"""Генерация отчёта ALVISA в форматах DOCX и XLSX."""
import os

BASE = "/home/wuying/.accio/accounts/1781580919/agents/DID-82AD6B-9682AD6BU1786290-0502-C77484/project"
DOCX_PATH = os.path.join(BASE, "ALVISA_поставщики_упаковки_ЦФО.docx")
XLSX_PATH = os.path.join(BASE, "ALVISA_поставщики_упаковки_ЦФО.xlsx")

# ---------- Данные ----------
HEADERS_LABELS = ["Компания", "Город", "Специализация", "Контакты (с сайта)"]
LABELS = [
    ["ССЛ Контур (CCL Label Россия)", "Подольск, МО",
     "Самоклейка, термоусадочные, этикетки с защитой; часть глобальной CCL Industries; работа с крупными алкогольными брендами",
     "ccl-kontur.ru · +7 (495) 660-1886"],
    ["Солви Пак", "Москва",
     "Самоклейка (флексо/цифра/офсет), этикетки для водки и вина, DataMatrix «Честный знак», на рынке с 2007",
     "solvipak.ru · +7 (495) 540-53-04 · sales@solvipak.ru"],
    ["Глосс Лейбл", "Москва",
     "Цифровая и флексопечать, винная этикетка, металлизированная бумага и плёнки",
     "glloss.ru · +7 (495) 771-06-11"],
    ["Печатный Экспресс", "Москва",
     "Премиальная алкогольная этикетка, тиснение, конгрев, текстурные бумаги",
     "pe-f.ru · +7 (495) 739-99-33"],
    ["БГ Стрелец", "Подольск, МО (по данным отрасли)",
     "Этикетки для водки, печать DataMatrix, аккредитованная типография «Честного знака»",
     "flexo.ru · +7 (495) 221-90-69"],
    ["Варнис", "Москва",
     "Промышленная флексопечать самоклейки для массового сегмента (водка, пиво), большие тиражи",
     "varnis.ru · +7 (495) 792-09-22"],
    ["Ральф Медиа", "Калуга",
     "Самоклейка для напитков и настоек, узкорулонная флексопечать, охват Калужской/Тульской/Брянской обл.",
     "kaluga.ralfmedia.ru · 8 (800) 707-26-98"],
    ["Полиграф-Защита", "Москва",
     "Защищённая печать: голограммы, скрытые знаки, имитация акцизных марок",
     "printprotect.ru · +7 (495) 641-31-00"],
]

HEADERS_CORR = ["Компания", "Площадка (ЦФО)", "Специализация", "Контакты (с сайта)"]
CORR = [
    ["Готэк (группа)", "Железногорск, Курская обл.; Новомосковск, Тульская обл.",
     "Крупнейший производитель упаковки в РФ: гофрокартон, транспортная и потребительская упаковка, многоцветная флексопечать, упаковка для алкоголя",
     "gotek.ru · +7 (47148) 4-11-11"],
    ["Архбум (АО «Архангельский ЦБК»)", "Истра, МО; Масловский, Воронежская обл.",
     "Гофроупаковка полного цикла: сложная высечка, 4-клапанные короба, товарный гофрокартон, флексопечать",
     "arkhbum.com"],
    ["ППГК (Павлово-Посадский гофрокомбинат)", "Павловский Посад, МО",
     "Одна из 10 крупнейших компаний РФ по гофрокартону и гофротаре, с 2008 г.",
     "ppgk.ru · +7 (495) 960-19-22"],
    ["Ново Пакаджинг ББ (экс-Stora Enso)", "Балабаново, Калужская обл.; Луховицы, МО",
     "Гофроупаковка с флексо- и офсетной печатью, каширование, дизайн-студия, на рынке с 1997 г.",
     "novopackbb.ru · 8 (800) 200-94-00 · sales@novopackbb.ru"],
    ["Илим Гофра (Группа «Илим»)", "Дмитров, МО",
     "Топ-10 производителей гофроупаковки РФ, полный цикл",
     "ilimgroup.ru · +7 (495) 733-94-30"],
    ["СФТ Групп", "Кувшиново, Тверская обл. (Каменская БКФ — тарный картон, 300 тыс. т/год); Алексин, Тульская обл. (гофроупаковка)",
     "Вертикально-интегрированный холдинг: своё сырьё + гофропроизводство в ЦФО",
     "sftgroup.ru/structure/kbkf"],
    ["Гофрон (АО)", "Московская обл. (по данным отрасли), группа ДАФ",
     "Гофрокартон с 1969 г.: 3/5/7-слойный, белый/бурый покровный слой, цветная печать, нестандартные конструкции",
     "gofron.ru · +7 (496) 692-08-90"],
    ["Л-ПАК", "Липецк",
     "Полный цикл: 3–5-слойный гофрокартон, флексопечать, влагопрочная упаковка",
     "l-pak.ru · 8 (800) 700-73-88"],
]

HEADERS_GIFT = ["Компания", "Город", "Специализация", "Контакты (с сайта)"]
GIFT = [
    ["MahaPack", "Москва",
     "Кашированные rigid box, коробки для бутылок и алкогольных наборов, ложементы (ЭВА, флок, поролон), тиснение фольгой, 3D-лак, малые и оптовые тиражи",
     "mahapack.ru · +7 (495) 374-90-83"],
    ["Яснополянская фабрика тары и упаковки", "Тула",
     "Картонно-навивные тубы, футляры, комбинированные банки для вина, коньяка, водки, шампанского; производство с 2001 г.",
     "tara-upakovka.ru · +7 (4872) 50-29-06"],
    ["FineArt Box", "Москва",
     "Rigid box премиум-класса: коробки-книжки, пеналы, ложементы шёлк/ЭВА; виски, коньяк, ювелирка",
     "fineartbox.ru · +7 (495) 215-09-77"],
    ["БВ-Картон", "Москва / Балашиха",
     "Картонная упаковка, отдельный раздел «для алкогольной продукции»: коробки, пеналы, каширование, тиснение, флексо/офсет",
     "bv-karton.ru · +7 (499) 288-86-70"],
    ["Все Короба", "Москва",
     "Типография полного цикла: подарочные коробки для бутылок, коробки с ложементом, микрогофрокартон, тиснение/шелкография",
     "vsekoroba.ru · +7 (985) 044-84-46 · upakovka@vsekoroba.ru"],
    ["УпакСтиль", "Москва",
     "Элитная упаковка для алкогольных наборов: переплётный картон, дерево, кожа, бархат; дизайн-услуги, с 2000 г.",
     "upakstil.ru · +7 (495) 775-86-83"],
]

PICKS = [
    ("Этикетки",
     ["Масс-сегмент (водка, большие тиражи): Варнис, БГ Стрелец, Солви Пак — оптимальны цена/объём.",
      "Премиум (вино, коньяк, виски): Печатный Экспресс, Глосс Лейбл, Солви Пак.",
      "Требования к маркировке: все перечисленные работают с DataMatrix/«Честный знак»; для усиленной защиты — Полиграф-Защита."]),
    ("Гофроупаковка",
     ["Крупные тиражи транспортной/групповой тары: Готэк, Архбум, ППГК, Илим Гофра — лучшие цены на больших объёмах.",
      "Потребительская упаковка с качественной печатью (премиум, каширование): Ново Пакаджинг ББ, СФТ Упаковка Алексин.",
      "Ценовая устойчивость по сырью: СФТ Групп (собственный тарный картон), Архбум (своя сырьевая база АЦБК)."]),
    ("Сувенирная упаковка",
     ["Rigid box / премиум-наборы: MahaPack, FineArt Box, УпакСтиль.",
      "Тубусы/футляры (миллионные тиражи): Яснополянская фабрика.",
      "Средние тиражи, гибкость и короткие сроки: БВ-Картон, Все Короба."]),
]

CRITERIA = [
    "Прямой контракт с заводом — исключить посредников: проверять наличие собственных цехов (высечка, кашировка, флексо) на сайте/при аудите.",
    "Консолидация объёмов — объединить заказы по категориям (этикетки водки + вина; гофро по всем СКУ) для накопительных скидок.",
    "Логистика ЦФО — все перечисленные площадки в пределах 1–2 дней доставки до Москвы/областей; у многих (Солви Пак, БВ-Картон) бесплатная доставка по МО.",
    "Условия платежа — добиваться отсрочки 30–60 дней (крупные заводы — Готэк, Архбум, ППГК — работают с отсрочкой при годовых контрактах).",
    "Соответствие требованиям алкогольного рынка — печать DataMatrix/«Честный знак», сертификаты ISO, пищевая безопасность красок для контакта с бутылкой.",
    "Образцы перед тиражом — требовать сигнальные образцы (штамп/пробный оттиск) за 2–3 недели до запуска.",
]

STEPS = [
    "Сформировать ТЗ по категориям: тип этикетки (самоклейка/клеевая), размер, бумага, тираж в год; размеры и марка гофрокартона, наличие печати; конструкция подарочной упаковки.",
    "Разослать RFQ: этикетки — 3–4 типографии (Варнис/БГ Стрелец/Солви Пак + премиум-одна); гофро — Готэк, Архбум, ППГК, Ново Пакаджинг ББ; сувенирная — MahaPack, Яснополянская фабрика, БВ-Картон.",
    "Сравнить КП по цене за единицу, оснастке (клише/штанцформы), МОQ, срокам, доставке.",
    "Аудит 1–2 финалистов (проверка мощностей и систем качества), заказать образцы.",
    "Годовой контракт + отсрочка платежа с фиксацией цены на квартал.",
]

# Колонки для сравнения КП (заполняются после рассылки RFQ)
RFQ_HEADERS = ["Цена за ед., ₽", "МОQ", "Срок поставки, дней", "Оснастка (клише/штанцформа), ₽",
               "Доставка", "Отсрочка платежа", "Дата КП", "Примечания"]
RFQ_WIDTHS = [14, 12, 14, 18, 20, 14, 12, 30]

# ---------- DOCX ----------
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

doc = Document()

# Стили
style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(10)

for s in doc.sections:
    s.left_margin = Cm(1.5)
    s.right_margin = Cm(1.5)
    s.top_margin = Cm(1.5)
    s.bottom_margin = Cm(1.5)

def h1(text):
    p = doc.add_heading(text, level=1)
    for r in p.runs:
        r.font.color.rgb = RGBColor(0x1F, 0x3B, 0x5C)
    return p

def h2(text):
    p = doc.add_heading(text, level=2)
    for r in p.runs:
        r.font.color.rgb = RGBColor(0x2E, 0x5E, 0x8C)
    return p

def para(text, bold=False):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    return p

def bullets(items):
    for it in items:
        doc.add_paragraph(it, style="List Bullet")

def add_table(headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Light Grid Accent 1"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, htext in enumerate(headers):
        hdr[i].text = htext
        for p in hdr[i].paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(9)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = val
            for p in cells[i].paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9)
    # Ширина колонок
    widths = [Cm(3.2), Cm(3.0), Cm(7.0), Cm(4.5)]
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = w
    doc.add_paragraph()

# Титул
title = doc.add_heading("Закупка упаковки для ALVISA: поставщики ЦФО", level=0)
for r in title.runs:
    r.font.color.rgb = RGBColor(0x1F, 0x3B, 0x5C)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
r = p.add_run("Дата отчёта: август 2026 · Категории: этикетки · гофроупаковка · сувенирная (подарочная) упаковка\n"
              "Принцип: только прямые производители Центрального федерального округа (Москва, МО, Калужская, Тульская, Тверская, Курская, Липецкая обл. и др.), без посредников.")
r.italic = True
r.font.size = Pt(9)

note = doc.add_paragraph()
nr = note.add_run("Примечание: все контакты взяты с официальных сайтов компаний (проверены 10.08.2026). "
                  "Объёмы/мощности, отмеченные «по данным отрасли», взяты из отраслевых каталогов и требуют подтверждения при переговорах.")
nr.font.size = Pt(9)
nr.italic = True

# 1. Этикетки
h1("1. Этикетки (самоклеящиеся, клеевые, с тиснением, DataMatrix)")
add_table(HEADERS_LABELS, LABELS)

# 2. Гофроупаковка
h1("2. Гофроупаковка (гофрокартон, ящики, групповая тара, упаковка с печатью)")
add_table(HEADERS_CORR, CORR)

# 3. Сувенирная
h1("3. Сувенирная / подарочная упаковка (rigid box, тубы, коробки для наборов)")
add_table(HEADERS_GIFT, GIFT)

# 4. Рекомендации
h1("4. Рекомендации по выбору (лучшие условия)")
for cat, items in PICKS:
    h2(cat)
    bullets(items)

# 5. Критерии
h1("5. Критерии «лучших условий» при прямых закупках")
for i, c in enumerate(CRITERIA, 1):
    para(f"{i}. {c}")

# 6. План действий
h1("6. План действий (следующие шаги)")
for i, s in enumerate(STEPS, 1):
    para(f"{i}. {s}")

foot = doc.add_paragraph()
fr = foot.add_run("Данные актуальны на август 2026 г. Цены и МОQ не публикуются — запрашиваются у производителей. "
                  "Часть показателей мощностей (млн м²/год и т.п.) не подтверждена на официальных сайтах и помечена как «по данным отрасли».")
fr.italic = True
fr.font.size = Pt(9)

doc.save(DOCX_PATH)
print("DOCX saved:", DOCX_PATH)

# ---------- XLSX ----------
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()

HEAD_FILL = PatternFill("solid", fgColor="1F3B5C")
RFQ_FILL = PatternFill("solid", fgColor="C55A11")
HEAD_FONT = Font(bold=True, color="FFFFFF", size=11)
WRAP = Alignment(wrap_text=True, vertical="top")
THIN = Border(*[Side(style="thin", color="BFBFBF")] * 4)

def make_sheet(ws, title, headers, rows, widths, rfq_headers=None, rfq_widths=None):
    ws.title = title
    ws.append([title.upper()])
    ws["A1"].font = Font(bold=True, size=14, color="1F3B5C")
    ws.append([])
    ws.append(headers + (rfq_headers or []))
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=3, column=c)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN
    if rfq_headers:
        for c in range(len(headers) + 1, len(headers) + len(rfq_headers) + 1):
            cell = ws.cell(row=3, column=c)
            cell.fill = RFQ_FILL
            cell.font = HEAD_FONT
            cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            cell.border = THIN
    for row in rows:
        ws.append(list(row) + ["—"] * (len(rfq_headers or [])))
    for r in range(4, ws.max_row + 1):
        for c in range(1, len(headers) + len(rfq_headers or []) + 1):
            cell = ws.cell(row=r, column=c)
            cell.alignment = WRAP
            cell.border = THIN
    for i, w in enumerate(widths + (rfq_widths or []), 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A4"

ws1 = wb.active
make_sheet(ws1, "Этикетки", HEADERS_LABELS, LABELS, [28, 22, 70, 42], RFQ_HEADERS, RFQ_WIDTHS)

ws2 = wb.create_sheet()
make_sheet(ws2, "Гофроупаковка", HEADERS_CORR, CORR, [30, 40, 70, 40], RFQ_HEADERS, RFQ_WIDTHS)

ws3 = wb.create_sheet()
make_sheet(ws3, "Сувенирная упаковка", HEADERS_GIFT, GIFT, [30, 20, 70, 42], RFQ_HEADERS, RFQ_WIDTHS)

# Лист "Рекомендации"
ws4 = wb.create_sheet()
ws4.title = "Рекомендации и план"
ws4.append(["РЕКОМЕНДАЦИИ И ПЛАН ЗАКУПКИ"])
ws4["A1"].font = Font(bold=True, size=14, color="1F3B5C")
row = 3
for cat, items in PICKS:
    ws4.cell(row=row, column=1, value=cat).font = Font(bold=True, size=12, color="2E5E8C")
    row += 1
    for it in items:
        ws4.cell(row=row, column=1, value="• " + it).alignment = WRAP
        ws4.cell(row=row, column=1).border = THIN
        row += 1
    row += 1
ws4.cell(row=row, column=1, value="КРИТЕРИИ ЛУЧШИХ УСЛОВИЙ").font = Font(bold=True, size=12, color="2E5E8C")
row += 1
for i, c in enumerate(CRITERIA, 1):
    ws4.cell(row=row, column=1, value=f"{i}. {c}").alignment = WRAP
    ws4.cell(row=row, column=1).border = THIN
    row += 1
row += 1
ws4.cell(row=row, column=1, value="ПЛАН ДЕЙСТВИЙ").font = Font(bold=True, size=12, color="2E5E8C")
row += 1
for i, s in enumerate(STEPS, 1):
    ws4.cell(row=row, column=1, value=f"{i}. {s}").alignment = WRAP
    ws4.cell(row=row, column=1).border = THIN
    row += 1
ws4.column_dimensions["A"].width = 120

wb.save(XLSX_PATH)
print("XLSX saved:", XLSX_PATH)
