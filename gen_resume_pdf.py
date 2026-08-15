# -*- coding: utf-8 -*-
"""Generate a compact one-page PDF resume with Cyrillic support."""
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.colors import HexColor
from reportlab.pdfgen import canvas

FONT_DIR = '/usr/share/fonts/truetype/dejavu/'
DARK = HexColor('#1F3A5F')
GREY = HexColor('#444444')

PAGE_W, PAGE_H = A4
MARGIN = 1.4 * cm
LINE_W = PAGE_W - 2 * MARGIN
y = PAGE_H - MARGIN


def setup_fonts():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    pdfmetrics.registerFont(TTFont('DejaVu', FONT_DIR + 'DejaVuSans.ttf'))
    pdfmetrics.registerFont(TTFont('DejaVuB', FONT_DIR + 'DejaVuSans-Bold.ttf'))


def draw_heading(text):
    global y
    y -= 6
    c.setFont('DejaVuB', 10.5)
    c.setFillColor(DARK)
    c.drawString(MARGIN, y, text.upper())
    y -= 4
    c.setStrokeColor(DARK)
    c.setLineWidth(0.6)
    c.line(MARGIN, y, MARGIN + LINE_W, y)
    y -= 9


def wrap(text, font, size, max_w):
    words = text.split(' ')
    lines, cur = [], ''
    for w in words:
        t = (cur + ' ' + w).strip()
        if c.stringWidth(t, font, size) <= max_w:
            cur = t
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def draw_text(text, size=9.5, bold=False, color=HexColor('#111111'), indent=0, after=2, leading=12):
    global y
    font = 'DejaVuB' if bold else 'DejaVu'
    x = MARGIN + indent
    for line in wrap(text, font, size, LINE_W - indent):
        if y < 1.5 * cm:
            return False
        c.setFont(font, size)
        c.setFillColor(color)
        c.drawString(x, y, line)
        y -= leading
    y -= after
    return True


def draw_bullet(text):
    global y
    if y < 1.5 * cm:
        return False
    c.setFont('DejaVu', 9.5)
    c.setFillColor(HexColor('#111111'))
    c.drawString(MARGIN, y, '\u2022')
    for line in wrap(text, 'DejaVu', 9.5, LINE_W - 14):
        if y < 1.5 * cm:
            return False
        c.drawString(MARGIN + 14, y, line)
        y -= 12
    y -= 2
    return True


c = canvas.Canvas('Резюме_Шаламков.pdf', pagesize=A4)
setup_fonts()

# Header
c.setFont('DejaVuB', 16)
c.setFillColor(DARK)
c.drawCentredString(PAGE_W / 2, y, 'ШАЛАМКОВ ВАДИМ АЛЕКСАНДРОВИЧ')
y -= 22
c.setFont('DejaVuB', 11.5)
c.setFillColor(GREY)
c.drawCentredString(PAGE_W / 2, y, 'Менеджер по закупкам')
y -= 16
c.setFont('DejaVu', 9)
c.setFillColor(HexColor('#333333'))
c.drawCentredString(PAGE_W / 2, y, 'Телефон: +7 910 785-00-07    |    Email: shalamkov96@mail.ru')
y -= 20

draw_heading('О себе')
draw_text('Индивидуальный предприниматель в сфере закупки и перепродажи упаковочных материалов: '
          'стрейч-плёнка, скотч, термоэтикетка, гофрокартон. Специализируюсь на снабжении производственных '
          'предприятий: анализирую потребности клиентов и их текущие закупочные цены, нахожу поставщиков '
          'с более выгодными условиями и зарабатываю на разнице в цене. Постоянный мониторинг цен, '
          'переговоры об отсрочке платежа, выстраивание логистических цепочек.', after=4)

draw_heading('Опыт работы')
draw_text('Индивидуальный предприниматель — закупка и перепродажа упаковочных материалов, '
          'с 2024 года по настоящее время', bold=True, after=1)
for b in ['Снабжение производственных предприятий упаковочными материалами: стрейч-плёнка, скотч, '
          'термоэтикетка, гофрокартон.',
          'Анализ потребностей клиентов и их текущих закупочных цен; поиск поставщиков с более выгодными ценами.',
          'Проведение сделок, доход за счёт разницы в цене.',
          'Мониторинг цен поставщиков, переговоры об условиях отсрочки платежа.',
          'Выстраивание логистических цепочек поставок.',
          'Ведение документооборота: договоры, счета, закрывающие документы.']:
    draw_bullet(b)

draw_heading('Ключевые достижения')
for b in ['Снижение затрат клиентов на упаковку на 5–10% за счёт постоянного мониторинга цен поставщиков.',
          'Получение у поставщиков лучших условий отсрочки платежа.',
          'Выстраивание эффективных логистических цепочек поставок.']:
    draw_bullet(b)

draw_heading('Образование')
draw_text('РАНХиГС (Российская академия народного хозяйства и государственной службы)', bold=True, after=1)
draw_text('Специальность: Юриспруденция. Квалификация: юрист.', after=4)

draw_heading('Навыки')
for b in ['Закупки и снабжение: поиск поставщиков, анализ коммерческих предложений, переговоры по ценам '
          'и условиям оплаты (отсрочка), договорная работа.',
          'Мониторинг и анализ цен, выстраивание логистических цепочек.',
          'Упаковочные материалы: стрейч-плёнка, скотч, термоэтикетка, гофрокартон.',
          'Знание рынка упаковочных материалов.']:
    draw_bullet(b)

draw_heading('Языки')
draw_bullet('Русский — родной')

c.showPage()
c.save()
print('PDF saved')
