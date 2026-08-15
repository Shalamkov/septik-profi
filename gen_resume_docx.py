# -*- coding: utf-8 -*-
"""Generate a clean DOCX resume from structured data."""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()

# Page margins
for section in doc.sections:
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

# Base style
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)

DARK = RGBColor(0x1F, 0x3A, 0x5F)
GREY = RGBColor(0x44, 0x44, 0x44)


def add_heading(text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(13)
    run.font.color.rgb = DARK
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    # underline separator
    sep = doc.add_paragraph()
    r = sep.add_run('─' * 60)
    r.font.color.rgb = DARK
    r.font.size = Pt(6)
    sep.paragraph_format.space_after = Pt(6)


def add_line(text, bold=False, size=11, color=None, space_after=2, italic=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    p.paragraph_format.space_after = Pt(space_after)
    return p


def add_bullet(text):
    p = doc.add_paragraph(text, style='List Bullet')
    p.paragraph_format.space_after = Pt(2)
    for run in p.runs:
        run.font.size = Pt(11)


# Header
name = add_line('ШАЛАМКОВ ВАДИМ АЛЕКСАНДРОВИЧ', bold=True, size=20, color=DARK, space_after=2)
name.alignment = WD_ALIGN_PARAGRAPH.CENTER

pos = add_line('Менеджер по закупкам', bold=True, size=14, color=GREY, space_after=8)
pos.alignment = WD_ALIGN_PARAGRAPH.CENTER

cont = add_line('Телефон: +7 910 785-00-07   |   Email: shalamkov96@mail.ru', size=10.5, space_after=12)
cont.alignment = WD_ALIGN_PARAGRAPH.CENTER


# About
add_heading('О СЕБЕ')
add_line('Индивидуальный предприниматель в сфере закупки и перепродажи упаковочных материалов: '
         'стрейч-плёнка, скотч, термоэтикетка, гофрокартон. Специализируюсь на снабжении '
         'производственных предприятий: анализирую потребности клиентов и их текущие закупочные '
         'цены, нахожу поставщиков с более выгодными условиями и зарабатываю на разнице в цене. '
         'Постоянный мониторинг цен, переговоры об отсрочке платежа, выстраивание логистических цепочек.')

# Experience
add_heading('ОПЫТ РАБОТЫ')
add_line('Индивидуальный предприниматель — закупка и перепродажа упаковочных материалов, '
         'с 2024 года по настоящее время', bold=True)
add_bullet('Снабжение производственных предприятий упаковочными материалами: стрейч-плёнка, скотч, термоэтикетка, гофрокартон.')
add_bullet('Анализ потребностей клиентов и их текущих закупочных цен; поиск поставщиков с более выгодными ценами.')
add_bullet('Проведение сделок, доход за счёт разницы в цене.')
add_bullet('Мониторинг цен поставщиков, переговоры об условиях отсрочки платежа.')
add_bullet('Выстраивание логистических цепочек поставок.')
add_bullet('Ведение документооборота: договоры, счета, закрывающие документы.')

# Achievements
add_heading('КЛЮЧЕВЫЕ ДОСТИЖЕНИЯ')
add_bullet('Снижение затрат клиентов на упаковку на 5–10% за счёт постоянного мониторинга цен поставщиков.')
add_bullet('Получение у поставщиков лучших условий отсрочки платежа.')
add_bullet('Выстраивание эффективных логистических цепочек поставок.')

# Education
add_heading('ОБРАЗОВАНИЕ')
add_line('РАНХиГС (Российская академия народного хозяйства и государственной службы)', bold=True)
add_line('Специальность: Юриспруденция. Квалификация: юрист.')

# Skills
add_heading('НАВЫКИ')
add_bullet('Закупки и снабжение: поиск поставщиков, анализ коммерческих предложений, переговоры по ценам и условиям оплаты (отсрочка), договорная работа.')
add_bullet('Мониторинг и анализ цен, выстраивание логистических цепочек.')
add_bullet('Упаковочные материалы: стрейч-плёнка, скотч, термоэтикетка, гофрокартон.')
add_bullet('[Проверьте и дополните: 1С, Excel, CRM и т.д.]')

# Languages
add_heading('ЯЗЫКИ')
add_bullet('Русский — родной')

# Additional
add_heading('ДОПОЛНИТЕЛЬНО')
add_line('[Курсы и сертификаты, водительские права, готовность к командировкам, хобби — по желанию]')

doc.save('Резюме_Шаламков.docx')
print('DOCX saved')
