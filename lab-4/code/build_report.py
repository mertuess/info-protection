#!/usr/bin/env python3
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

BASE = Path(__file__).resolve().parent.parent
TEMPLATE = BASE.parent / "template.docx"
OUTPUT = BASE / "otchet-lab4.docx"
SHOTS = BASE / "shots"
ASSETS = BASE / "report_assets"


def set_run_font(run, size=14, bold=False, italic=False, font="Times New Roman"):
    run.font.name = font
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), font)
    rfonts.set(qn("w:hAnsi"), font)
    rfonts.set(qn("w:eastAsia"), font)


def clear_document_body(document):
    body = document._element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def configure_styles(document):
    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(14)
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for key in ("w:ascii", "w:hAnsi", "w:eastAsia"):
        rfonts.set(qn(key), "Times New Roman")
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.first_line_indent = Cm(0)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    h1 = document.styles["Heading 1"]
    h1.font.name = "Times New Roman"
    h1.font.size = Pt(16)
    h1.font.bold = True
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h1.paragraph_format.space_before = Pt(0)
    h1.paragraph_format.space_after = Pt(10)
    h1.paragraph_format.keep_with_next = True

    h2 = document.styles["Heading 2"]
    h2.font.name = "Times New Roman"
    h2.font.size = Pt(14)
    h2.font.bold = True
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h2.paragraph_format.space_before = Pt(10)
    h2.paragraph_format.space_after = Pt(4)
    h2.paragraph_format.keep_with_next = True


def add_page_number_footer(document):
    section = document.sections[0]
    section.different_first_page_header_footer = True
    footer = section.footer
    footer.is_linked_to_previous = False
    paragraph = footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    set_run_font(run, 10)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.extend([begin, instr, separate, text, end])


def add_paragraph(document, parts, indent=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                  size=14, space_after=0, line_spacing=1.5):
    paragraph = document.add_paragraph()
    paragraph.alignment = align
    paragraph.paragraph_format.line_spacing = line_spacing
    paragraph.paragraph_format.first_line_indent = Cm(1.25) if indent else Cm(0)
    paragraph.paragraph_format.space_after = Pt(space_after)
    if isinstance(parts, str):
        parts = [(parts, False)]
    else:
        parts = [(part, False) if isinstance(part, str) else part for part in parts]
    for text, bold in parts:
        run = paragraph.add_run(text)
        set_run_font(run, size=size, bold=bold)
    return paragraph


def add_bullet(document, text, bold_prefix=None):
    paragraph = document.add_paragraph(style="List Paragraph")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.left_indent = Cm(1.25)
    paragraph.paragraph_format.first_line_indent = Cm(-0.6)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_after = Pt(0)
    marker = paragraph.add_run("•\t")
    set_run_font(marker)
    if bold_prefix and text.startswith(bold_prefix):
        first = paragraph.add_run(bold_prefix)
        set_run_font(first, bold=True)
        rest = paragraph.add_run(text[len(bold_prefix):])
        set_run_font(rest)
    else:
        run = paragraph.add_run(text)
        set_run_font(run)


def add_caption(document, text, center=False):
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing = 1.0
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(4)
    paragraph.paragraph_format.keep_with_next = not center
    run = paragraph.add_run(text)
    set_run_font(run, size=11)


def add_figure(document, filename, caption, width_cm=16.2):
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run()
    run.add_picture(str(filename), width=Cm(width_cm))
    add_caption(document, caption, center=True)


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), fill)
    tc_pr.append(shading)


def add_table(document, headers, rows, widths=None, font_size=11):
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    header = table.rows[0]
    tr_pr = header._tr.get_or_add_trPr()
    header_flag = OxmlElement("w:tblHeader")
    header_flag.set(qn("w:val"), "true")
    tr_pr.append(header_flag)
    no_split = OxmlElement("w:cantSplit")
    tr_pr.append(no_split)
    for index, text in enumerate(headers):
        cell = header.cells[index]
        if widths:
            cell.width = Cm(widths[index])
        shade_cell(cell, "D9E2F3")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.first_line_indent = Cm(0)
        paragraph.paragraph_format.line_spacing = 1.0
        run = paragraph.add_run(text)
        set_run_font(run, size=font_size, bold=True)
    for values in rows:
        row = table.add_row()
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
        for index, text in enumerate(values):
            cell = row.cells[index]
            if widths:
                cell.width = Cm(widths[index])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cell.paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.first_line_indent = Cm(0)
            paragraph.paragraph_format.line_spacing = 1.0
            run = paragraph.add_run(str(text))
            set_run_font(run, size=font_size)
    return table


def add_code_block(document, text, font_size=9, shaded=True):
    lines = text.strip("\n").splitlines()
    for index, line in enumerate(lines):
        paragraph = document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        paragraph.paragraph_format.first_line_indent = Cm(0)
        paragraph.paragraph_format.left_indent = Cm(0.25)
        paragraph.paragraph_format.right_indent = Cm(0.1)
        paragraph.paragraph_format.line_spacing = 1.0
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.keep_with_next = index < len(lines) - 1
        if shaded:
            p_pr = paragraph._p.get_or_add_pPr()
            shading = OxmlElement("w:shd")
            shading.set(qn("w:fill"), "F2F2F2")
            p_pr.append(shading)
        run = paragraph.add_run(line if line else " ")
        set_run_font(run, size=font_size, font="Consolas")


def add_listing_file(document, filename, caption, start=1, end=None, numbered=True,
                     font_size=8.5):
    add_caption(document, caption)
    lines = Path(filename).read_text(encoding="utf-8").splitlines()
    if end is None:
        end = len(lines)
    chunk = lines[start - 1:end]
    if numbered:
        chunk = [f"{number:>3}  {line}" for number, line in enumerate(chunk, start=start)]
    add_code_block(document, "\n".join(chunk), font_size=font_size)


def add_title_page(document):
    for _ in range(4):
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.line_spacing = 1.0

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run("ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ №4")
    set_run_font(run, size=18, bold=True)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run("по предмету «Защита информации»")
    set_run_font(run, size=14, bold=True, italic=True)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run("на тему:")
    set_run_font(run, size=14)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run("Симметричное шифрование: режимы блочных шифров и повторное использование IV")
    set_run_font(run, size=15, bold=True)

    for _ in range(7):
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.line_spacing = 1.0

    paragraph = document.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing = 1.0
    run = paragraph.add_run("Выполнили студенты 4 курса:")
    set_run_font(run, size=12)

    paragraph = document.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing = 1.0
    run = paragraph.add_run("Тюриков Дмитрий Евгеньевич,")
    set_run_font(run, size=12, bold=True)

    paragraph = document.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing = 1.0
    run = paragraph.add_run("Дудорова Екатерина Алексеевна")
    set_run_font(run, size=12, bold=True)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.line_spacing = 1.0
    run = paragraph.add_run("09.03.01 Информатика и вычислительная техника, Виртуальные технологии и дизайн")
    set_run_font(run, size=12)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.line_spacing = 1.0
    run = paragraph.add_run("(БИВТ-ВТД-23)")
    set_run_font(run, size=12)

    for _ in range(5):
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.line_spacing = 1.0

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run("17.12.2026")
    set_run_font(run, size=12)
    document.add_page_break()


def build_report():
    document = Document(TEMPLATE)
    clear_document_body(document)
    configure_styles(document)
    add_page_number_footer(document)

    document.core_properties.title = "Отчет по лабораторной работе №4. Симметричное шифрование"
    document.core_properties.author = "Тюриков Д.Е., Дудорова Е.А."

    add_title_page(document)

    document.add_heading("Цели и задачи", level=1)
    add_paragraph(document, [
        ("Цель работы: ", True),
        ("изучить симметричные алгоритмы шифрования, режимы работы блочных шифров и последствия ошибок при их использовании, в частности повторного применения ключей и векторов инициализации.", False),
    ])
    add_paragraph(document, [("Задачи:", True)], indent=False)
    tasks = [
        "Подготовить Crypto-VM с Ubuntu 22.04 LTS, OpenSSL, Python 3, библиотеками cryptography и Pillow.",
        "Зашифровать и расшифровать тестовый файл алгоритмами AES-128, AES-256 и ChaCha20.",
        "Сравнить режимы ECB и CBC по скорости работы и размеру выходных файлов.",
        "Продемонстрировать последствия повторного использования статического IV в режиме CBC.",
        "Зашифровать BMP-изображение в режиме AES-ECB, восстановить заголовок и визуализировать утечку структуры изображения.",
        "Реализовать режим CTR на Python поверх AES-ECB и сравнить результат со штатной реализацией OpenSSL.",
        "Провести дополнительный эксперимент с изменением байта шифртекста CTR и подготовить отчет со скриншотами.",
    ]
    for task in tasks:
        add_bullet(document, task)
    add_paragraph(document, "Все эксперименты выполнены на тестовых ключах, созданных только для лабораторного стенда. Ключи и IV хранились в отдельных файлах с правами доступа 600.")

    document.add_heading("Описание стенда", level=1)
    add_paragraph(document, [
        "Использовалась одна виртуальная машина Crypto-VM. Сетевой интерфейс 192.168.56.10 применялся только для служебного SSH-доступа; сами криптографические эксперименты сеть не использовали.",
    ])
    add_caption(document, "Таблица 1. Параметры лабораторного стенда")
    add_table(document, ["Параметр", "Значение"], [
        ["Гипервизор", "VirtualBox"],
        ["Виртуальная машина", "Crypto-VM"],
        ["Операционная система", "Ubuntu 22.04.5 LTS"],
        ["Процессор", "2 виртуальных ядра"],
        ["Оперативная память", "2 ГБ"],
        ["Диск", "20 ГБ"],
        ["Пользователь", "g3m"],
        ["Сетевой адрес", "192.168.56.10 (host-only, только для SSH)"],
        ["OpenSSL", "3.0.2"],
        ["Python", "3.10.12"],
        ["Python-библиотеки", "cryptography 3.4.8, Pillow 9.0.1"],
        ["Утилиты", "ImageMagick 6.9.11, Bash, time, cmp, sha256sum"],
        ["Рабочая директория", "~/lab4"],
    ], widths=[5.0, 11.2], font_size=11)

    document.add_heading("Ход выполнения", level=1)
    document.add_heading("Подготовка стенда и тестовых данных", level=2)
    add_paragraph(document, [
        "Перед выполнением работы проверены версии OpenSSL и Python, доступность библиотек cryptography и Pillow, а также наличие тестовых файлов. На рисунке 1 показаны параметры ОС и результаты проверки зависимостей.",
    ])
    add_figure(document, SHOTS / "01-environment-test-data.png", "Рисунок 1. Проверка окружения и тестовых файлов")
    add_paragraph(document, [
        "ImageMagick при первом создании BMP сформировал 32-битный файл с заголовком 138 байт. Для точного следования методическим указаниям изображение позднее было пересоздано как 24-битный BMP3 с заголовком 54 байта. Для демонстрации повторного IV длины двух текстовых файлов также были выровнены до одинакового значения 42 байта.",
    ])
    add_paragraph(document, [
        "Для AES-128, AES-256 и ChaCha20 сгенерированы отдельные тестовые ключи, для режимов с IV подготовлен 16-байтный вектор. На рисунке 2 приведены размеры файлов ключей и контрольные суммы SHA-256.",
    ])
    add_figure(document, SHOTS / "02-key-generation.png", "Рисунок 2. Генерация тестовых ключей и IV")
    add_caption(document, "Листинг 1. Основные команды базового уровня")
    add_code_block(document, """
KEY128=$(cat artifacts/aes128.key)
KEY256=$(cat artifacts/aes256.key)
IV=$(cat artifacts/iv.hex)
/usr/bin/time -f "%e" openssl enc -aes-128-cbc -K "$KEY128" -iv "$IV" \\
  -in test.txt -out artifacts/aes128_cbc.enc
openssl enc -d -aes-128-cbc -K "$KEY128" -iv "$IV" \\
  -in artifacts/aes128_cbc.enc -out artifacts/aes128_cbc.dec
cmp test.txt artifacts/aes128_cbc.dec
""", font_size=9)

    document.add_heading("Шифрование AES-128, AES-256 и ChaCha20", level=2)
    add_paragraph(document, [
        "Для каждого алгоритма выполнены прямое и обратное преобразование, после чего результат расшифрования сравнивался с исходным файлом утилитой cmp. Время измерялось командой /usr/bin/time с точностью до сотых долей секунды. На рисунке 3 показан результат выполнения сценария.",
    ])
    add_figure(document, SHOTS / "03-baseline-run.png", "Рисунок 3. Шифрование и расшифрование тестового файла")
    add_caption(document, "Таблица 2. Результаты базового шифрования файла размером 42 байта")
    add_table(document, ["Алгоритм", "Шифрование, с", "Расшифрование, с", "Размер шифртекста, байт"], [
        ["AES-128-CBC", "0.01", "0.01", "48"],
        ["AES-256-CBC", "0.01", "0.01", "48"],
        ["ChaCha20", "0.00", "0.00", "42"],
    ], widths=[4.7, 3.6, 3.8, 4.2], font_size=11)
    add_paragraph(document, [
        "Все три результата успешно прошли обратное преобразование. Для AES применялось дополнение PKCS#7, поэтому файл размером 42 байта увеличился до 48 байт. ChaCha20 является потоковым шифром и не добавляет дополнение, поэтому размер остался равным 42 байтам. Значения 0.00 для ChaCha20 означают, что время оказалось ниже разрешения используемого таймера.",
    ])

    document.add_heading("Сравнение режимов ECB и CBC", level=2)
    add_paragraph(document, [
        "Для получения измеримых значений скорости был подготовлен случайный файл размером 16 МиБ. На нем выполнены шифрование и расшифрование AES-128-ECB, AES-256-ECB, AES-128-CBC, AES-256-CBC и ChaCha20. Результат показан на рисунке 4.",
    ])
    add_figure(document, SHOTS / "04-mode-benchmark.png", "Рисунок 4. Сравнение режимов на файле 16 МиБ")
    add_caption(document, "Таблица 3. Скорость и размер шифртекста для файла 16 МиБ")
    add_table(document, ["Алгоритм и режим", "Шифрование, с", "Расшифрование, с", "Размер, байт"], [
        ["AES-128-ECB", "0.03", "0.03", "16 777 232"],
        ["AES-256-ECB", "0.03", "0.03", "16 777 232"],
        ["AES-128-CBC", "0.13", "0.04", "16 777 232"],
        ["AES-256-CBC", "0.05", "0.06", "16 777 232"],
        ["ChaCha20", "0.09", "0.04", "16 777 216"],
    ], widths=[5.0, 3.4, 3.6, 4.3], font_size=11)
    add_paragraph(document, [
        "Размеры AES-ECB и AES-CBC совпадают: в обоих режимах применяется блочное дополнение, добавляющее еще один 16-байтный блок. ChaCha20 работает как потоковый шифр и сохраняет исходный размер. ECB в проведенном замере оказался быстрее CBC, поскольку блоки ECB могут обрабатываться независимо, тогда как CBC требует последовательного вычисления цепочки. Приведенные значения являются одиночными измерениями и могут колебаться из-за планировщика и состояния кэша; для строгого бенчмаркинга требуется серия повторов.",
    ])

    document.add_heading("Повторное использование статического IV в CBC", level=2)
    add_paragraph(document, [
        "Были подготовлены два разных сообщения одинаковой длины с общим префиксом 34 байта. Оба файла зашифрованы AES-128-CBC с одним ключом и одним статическим IV. На рисунке 5 видно, что первые 32 байта шифртекста полностью совпадают, а различие начинается только с третьего блока.",
    ])
    add_figure(document, SHOTS / "05-iv-reuse.png", "Рисунок 5. Одинаковый префикс при повторном использовании IV")
    add_paragraph(document, [
        "Причина состоит в детерминированности CBC при фиксированных ключе и IV: одинаковые блоки открытого текста попадают в одинаковый контекст и дают одинаковые блоки шифртекста. Криптоаналитик не получает сам открытый текст, но узнает факт совпадения префиксов, их длину и границы блоков. Это позволяет строить словари, распознавать повторяющиеся записи и готовить атаки на протокол. Для CBC IV должен быть случайным и непредсказуемым для каждого сообщения; повторное использование статического IV недопустимо.",
    ])

    document.add_heading("Атака на ECB-режим BMP-изображения", level=2)
    add_paragraph(document, [
        "Изображение 200×200 было сохранено как 24-битный BMP3. На рисунке 6 подтверждены размеры и стандартный заголовок 54 байта.",
    ])
    add_figure(document, SHOTS / "06-bmp-standard.png", "Рисунок 6. Подготовка BMP3 с заголовком 54 байта")
    add_paragraph(document, [
        "Заголовок файла не шифровался. Пиксельная часть размером 120 000 байт зашифрована AES-128-ECB без дополнительного дополнения, после чего исходный заголовок был присоединен обратно. На рисунке 7 показано, что файл остается корректным BMP с прежними размерами.",
    ])
    add_figure(document, SHOTS / "07-ecb-bmp-created.png", "Рисунок 7. Восстановление BMP после ECB-шифрования пикселей")
    add_paragraph(document, [
        "На рисунке 8 результат дополнительно выведен в терминал, а на рисунке 9 приведено итоговое сравнение в графическом виде. Справа отчетливо сохраняется контур круга.",
    ])
    add_figure(document, SHOTS / "08-ecb-visual-leak.png", "Рисунок 8. Визуальная проверка ECB-изображения в терминале")
    add_figure(document, ASSETS / "images" / "ecb_compare.png", "Рисунок 9. Исходное изображение и результат AES-128-ECB")
    add_paragraph(document, [
        "В BMP большие области белого фона и черного круга состоят из повторяющихся 16-байтных последовательностей пикселей. ECB шифрует каждый блок независимо и детерминированно, поэтому одинаковые блоки превращаются в одинаковые блоки шифртекста. В результате граница между областями и силуэт объекта сохраняются. Это не означает взлом AES: утечка вызвана неправильным выбором режима. Для изображений и других данных с избыточностью ECB применять нельзя.",
    ])

    document.add_heading("Собственная реализация режима CTR", level=2)
    add_paragraph(document, [
        "Режим CTR реализован на Python поверх AES-ECB из библиотеки cryptography. Для каждого блока данных формируется 128-битный счетчик, который шифруется AES. Полученная гамма складывается с открытым текстом операцией XOR. Счетчик увеличивается на единицу после обработки каждого блока; для расшифрования используется та же операция XOR, что и для шифрования.",
    ])
    add_paragraph(document, [
        "Проверка выполнялась на файле 8 МиБ. Шифртексты собственной реализации и OpenSSL AES-256-CTR совпали побайтово и имеют одинаковую контрольную сумму SHA-256. Результаты показаны на рисунке 10 и в таблице 4.",
    ])
    add_figure(document, SHOTS / "09-ctr-benchmark.png", "Рисунок 10. Сравнение Python CTR с OpenSSL AES-256-CTR")
    add_caption(document, "Таблица 4. Результаты сравнения реализаций CTR на файле 8 МиБ")
    add_table(document, ["Реализация", "Шифрование, с", "Расшифрование, с", "Размер, байт"], [
        ["OpenSSL AES-256-CTR", "0.05", "0.06", "8 388 608"],
        ["Python CTR поверх AES-ECB", "3.01", "2.90", "8 388 608"],
    ], widths=[6.2, 3.3, 3.5, 3.2], font_size=11)
    add_paragraph(document, [
        "Python-реализация значительно медленнее штатной: библиотека OpenSSL использует оптимизированный машинный код и эффективную пакетную обработку, а учебный сценарий выполняет цикл и вызов блочного шифра для каждого 16-байтного блока на уровне Python. При этом криптографический результат полностью совпадает, что подтверждает правильность алгоритма.",
    ])
    add_listing_file(document, BASE / "code" / "ctr_mode.py", "Листинг 2. Полная реализация AES-CTR поверх AES-ECB", font_size=8.2)
    add_figure(document, SHOTS / "10-ctr-code.png", "Рисунок 11. Основная часть листинга CTR")

    document.add_heading("Дополнительно: изменение байта шифртекста CTR", level=2)
    add_paragraph(document, [
        "Для проверки отсутствия встроенной аутентификации в CTR один байт шифртекста был изменен операцией XOR с 0x01. После расшифрования изменился ровно один байт открытого текста, расположенный в той же позиции. Результат приведен на рисунке 12.",
    ])
    add_figure(document, SHOTS / "11-ctr-bitflip.png", "Рисунок 12. Изменение одного байта шифртекста CTR")
    add_paragraph(document, [
        "Это свойство удобно для потоковой обработки, но одновременно показывает необходимость аутентификации. Без MAC или AEAD злоумышленник может предсказуемо изменять отдельные байты сообщения. На практике следует использовать AES-GCM, ChaCha20-Poly1305 или схему Encrypt-then-MAC.",
    ])

    document.add_heading("Результаты", level=1)
    add_paragraph(document, [
        "В ходе работы полностью выполнены задания базового и продвинутого уровней. Получены следующие основные результаты:",
    ])
    results = [
        "AES-128-CBC, AES-256-CBC и ChaCha20 успешно зашифровали и восстановили тестовый файл; проверка cmp прошла для всех вариантов.",
        "На файле 16 МиБ измерены скорости ECB, CBC и ChaCha20; AES-режимы дали одинаковый размер шифртекста, ChaCha20 не увеличил размер данных.",
        "Повторное использование статического IV в CBC привело к совпадению первых 32 байт шифртекста для сообщений с общим префиксом.",
        "AES-ECB на BMP сохранил силуэт круга, что наглядно подтверждает утечку структуры изображения.",
        "Собственная CTR-реализация дала побайтово тот же результат, что OpenSSL AES-256-CTR; совпала и контрольная сумма SHA-256.",
        "Дополнительный эксперимент показал, что изменение одного байта CTR-шифртекста изменяет ровно один байт открытого текста без обнаружения ошибки.",
    ]
    for item in results:
        add_bullet(document, item)

    add_caption(document, "Таблица 5. Контрольные суммы основных шифртекстов")
    add_table(document, ["Артефакт", "SHA-256"], [
        ["AES-128-CBC, test.txt", "0f26511453a28a07ce652b364cfbd464b67b35f834dce6ca4ebbc02bb212bd34"],
        ["AES-256-CBC, test.txt", "b745c21f6e6ef3bbc868f7ccc3d47e260337b6e4fe1b381446bc9dfc6a668ab7"],
        ["ChaCha20, test.txt", "23a646947728b204ded2414c94f8a9dc4e9c77115a4f49d0048b36c529f43b71"],
        ["OpenSSL CTR / Python CTR", "f4fb5ac191fe7835c07b6773d5ac1a1e470fc96a3dd2a5032cdfe15a5ea44ec2"],
    ], widths=[5.0, 11.2], font_size=9)

    document.add_heading("Ответы на контрольные вопросы", level=1)
    document.add_heading("1. Отличие потоковых шифров от блочных", level=2)
    add_paragraph(document, [
        "Блочный шифр принимает блок фиксированной длины, например 128 бит, и выполняет над ним обратимое криптографическое преобразование. Для данных произвольной длины блочный шифр используется через режим: ECB, CBC, CTR и другие. Блочным режимам часто требуется дополнение, а распространение ошибки ограничено блоком или цепочкой блоков.",
    ])
    add_paragraph(document, [
        "Потоковый шифр формирует гамму и складывает ее с данными побитово или побайтово. ChaCha20 вырабатывает блоки гаммы из состояния, содержащего ключ, счетчик и nonce. Дополнение не требуется, размер сообщения не увеличивается, а один измененный бит шифртекста влияет только на соответствующий бит открытого текста. При этом потоковые режимы особенно чувствительны к повторному использованию nonce или IV. AES-CTR формально использует блочный AES, но благодаря счетчику и XOR ведет себя как потоковый шифр.",
    ])
    document.add_heading("2. Почему ECB нестоек для данных с избыточностью", level=2)
    add_paragraph(document, [
        "ECB шифрует каждый блок независимо и без randomization. Одинаковые 16-байтные блоки открытого текста при одном ключе всегда превращаются в одинаковые блоки шифртекста. Из-за этого сохраняются закономерности исходных данных: повторяющиеся поля, одинаковые записи, большие однородные области изображения. В лабораторной работе это проявилось в виде сохранившегося силуэта круга на BMP.",
    ])
    add_paragraph(document, [
        "ECB не обеспечивает диффузию между блоками и позволяет распознавать равенство блоков, строить словари соответствий и незаметно переставлять или дублировать блоки. Поэтому ECB не подходит для шифрования сообщений, файлов и изображений длиннее одного блока. Его можно рассматривать только как базовый примитив внутри других конструкций, но не как самостоятельный режим защиты данных.",
    ])
    document.add_heading("3. Роль IV и опасность его повторного использования", level=2)
    add_paragraph(document, [
        "Вектор инициализации рандомизирует шифрование: при одном ключе разные IV дают разные шифртексты даже для одинаковых сообщений. IV не обязан быть секретным, но для CBC он должен быть случайным и непредсказуемым, а для CTR/nonce — уникальным для каждого сообщения при данном ключе.",
    ])
    add_paragraph(document, [
        "При повторном использовании IV в CBC одинаковые префиксы сообщений дают одинаковые блоки шифртекста, как показано на рисунке 5. Это раскрывает равенство данных и облегчает атаки по выбранному открытому тексту. В потоковых режимах и CTR повторное использование IV катастрофично: одна и та же гамма применяется к разным сообщениям, поэтому C1 XOR C2 = P1 XOR P2 и злоумышленник получает XOR открытых текстов. Для GCM повтор nonce также нарушает аутентификацию. Поэтому IV должен генерироваться по правилам конкретного режима и никогда не повторяться в пределах срока жизни ключа.",
    ])

    document.add_heading("Выводы", level=1)
    add_paragraph(document, [
        "В лабораторной работе изучены симметричные алгоритмы AES-128, AES-256 и ChaCha20, а также режимы ECB, CBC и CTR. Эксперименты показали, что корректный алгоритм сам по себе не гарантирует безопасность: выбор режима и управление IV имеют критическое значение. ECB сохранил визуальную структуру BMP, статический IV в CBC позволил обнаружить общий префикс сообщений, а CTR подтвердил необходимость уникального nonce и аутентификации.",
    ])
    add_paragraph(document, [
        "Собственная реализация CTR поверх AES-ECB совпала с OpenSSL побайтово, что подтвердило понимание связи блочного шифра, счетчика и операции XOR. При этом учебная Python-реализация оказалась существенно медленнее оптимизированной библиотеки. Для практических систем следует применять проверенные AEAD-режимы, например AES-GCM или ChaCha20-Poly1305, обеспечивать уникальность nonce/IV и использовать криптографически стойкую генерацию случайных значений.",
    ])

    document.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    build_report()
