#!/usr/bin/env python3
import hashlib
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

BASE = Path(__file__).resolve().parent.parent
TEMPLATE = BASE.parent / "template.docx"
OUTPUT = BASE / "otchet-lab5.docx"
SHOTS = BASE / "shots"
REMOTE = BASE / "report_assets" / "remote"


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
    for key in ("w:ascii", "w:hAnsi", "w:eastAsia"):
        rfonts.set(qn(key), font)


def clear_body(document):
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

    # Удаляем старый колонтитул из шаблона, чтобы не было двух номеров страницы.
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    begin_run = paragraph.add_run()
    set_run_font(begin_run, 10)
    begin_run._r.append(begin)
    instr_run = paragraph.add_run()
    set_run_font(instr_run, 10)
    instr_run._r.append(instr)
    separate_run = paragraph.add_run()
    set_run_font(separate_run, 10)
    separate_run._r.append(separate)
    number_run = paragraph.add_run("1")
    set_run_font(number_run, 10)
    end_run = paragraph.add_run()
    set_run_font(end_run, 10)
    end_run._r.append(end)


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


def add_bullet(document, text):
    paragraph = document.add_paragraph(style="List Paragraph")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.left_indent = Cm(1.25)
    paragraph.paragraph_format.first_line_indent = Cm(-0.6)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_after = Pt(0)
    marker = paragraph.add_run("•\t")
    set_run_font(marker)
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
    tr_pr.append(OxmlElement("w:cantSplit"))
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
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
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
        paragraph.paragraph_format.keep_with_next = False
        if shaded:
            p_pr = paragraph._p.get_or_add_pPr()
            shading = OxmlElement("w:shd")
            shading.set(qn("w:fill"), "F2F2F2")
            p_pr.append(shading)
        run = paragraph.add_run(line if line else " ")
        set_run_font(run, size=font_size, font="Consolas")


def add_listing(document, filename, caption, font_size=7.6):
    add_caption(document, caption)
    lines = Path(filename).read_text(encoding="utf-8").splitlines()
    numbered = [f"{index:>3}  {line}" for index, line in enumerate(lines, start=1)]
    add_code_block(document, "\n".join(numbered), font_size=font_size)


def add_key_file(document, filename, title):
    add_caption(document, title)
    add_code_block(document, Path(filename).read_text(encoding="utf-8").strip(), font_size=7.8)


def add_title_page(document):
    for _ in range(4):
        document.add_paragraph().paragraph_format.line_spacing = 1.0

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    set_run_font(paragraph.add_run("ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ №5"), size=18, bold=True)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    set_run_font(paragraph.add_run("по предмету «Защита информации»"), size=14, bold=True, italic=True)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    set_run_font(paragraph.add_run("на тему:"), size=14)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    set_run_font(paragraph.add_run("Асимметричное шифрование и хеширование"), size=16, bold=True)

    for _ in range(7):
        document.add_paragraph().paragraph_format.line_spacing = 1.0

    for text, bold in (
        ("Выполнили студенты 4 курса:", False),
        ("Тюриков Дмитрий Евгеньевич,", True),
        ("Дудорова Екатерина Алексеевна", True),
    ):
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.first_line_indent = Cm(0)
        paragraph.paragraph_format.line_spacing = 1.0
        set_run_font(paragraph.add_run(text), size=12, bold=bold)

    for text in (
        "09.03.01 Информатика и вычислительная техника, Виртуальные технологии и дизайн",
        "(БИВТ-ВТД-23)",
    ):
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.first_line_indent = Cm(1.25)
        paragraph.paragraph_format.line_spacing = 1.0
        set_run_font(paragraph.add_run(text), size=12)

    for _ in range(5):
        document.add_paragraph().paragraph_format.line_spacing = 1.0

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    set_run_font(paragraph.add_run("18.12.2026"), size=12)
    document.add_page_break()


def build_report():
    document = Document(TEMPLATE)
    clear_body(document)
    configure_styles(document)
    add_page_number_footer(document)
    document.core_properties.title = "Отчет по лабораторной работе №5. Асимметричное шифрование и хеширование"
    document.core_properties.author = "Тюриков Д.Е., Дудорова Е.А."

    add_title_page(document)

    document.add_heading("Цели и задачи", level=1)
    add_paragraph(document, [
        ("Цель работы: ", True),
        ("освоить применение асимметричной криптографии для шифрования, создания цифровых подписей и протоколов обмена ключами, понять математическую основу стойкости алгоритмов.", False),
    ])
    add_paragraph(document, [("Задачи:", True)], indent=False)
    for task in [
        "Сгенерировать пару ключей RSA размером 2048 бит средствами OpenSSL.",
        "Зашифровать короткое сообщение открытым ключом и восстановить его закрытым ключом.",
        "Создать detached-подпись файла, проверить ее подлинность и реакцию на изменение данных.",
        "Вычислить SHA-256 и SHA3-256 до и после изменения одного байта, оценить лавинный эффект.",
        "Реализовать классический протокол Диффи-Хеллмана на стандартной группе FFDHE-2048.",
        "Смоделировать MitM-атаку с подменой публичных значений и перехватом сообщения.",
        "Добавить аутентификацию DH-значений подписью RSA-PSS и показать блокировку MitM.",
        "Оформить отчет со скриншотами, таблицами, ключами и полными листингами.",
    ]:
        add_bullet(document, task)
    add_paragraph(document, "Все ключи являются тестовыми и предназначены только для лабораторного стенда. Закрытые ключи сохранены с правами доступа 600.")

    document.add_heading("Описание стенда", level=1)
    add_paragraph(document, "Использована та же Crypto-VM, что и в лабораторной работе №4. Сетевой интерфейс 192.168.56.10 применялся только для служебного SSH-доступа; криптографические операции выполнялись локально на ВМ.")
    add_caption(document, "Таблица 1. Параметры лабораторного стенда")
    add_table(document, ["Параметр", "Значение"], [
        ["Гипервизор", "VirtualBox"],
        ["Виртуальная машина", "Crypto-VM"],
        ["Операционная система", "Ubuntu 22.04.5 LTS"],
        ["Процессор и память", "2 vCPU, 2 ГБ ОЗУ"],
        ["Пользователь", "g3m"],
        ["Сетевой адрес", "192.168.56.10 (host-only, только SSH)"],
        ["OpenSSL", "3.0.2"],
        ["Python", "3.10.12"],
        ["cryptography", "51.0.1 (обновлена в пользовательском site-packages)"],
        ["Дополнительно", "hashlib, AES-GCM, RSA-PSS, FFDHE-2048"],
        ["Рабочая директория", "~/lab5"],
    ], widths=[5.0, 11.2])

    document.add_heading("Ход выполнения", level=1)
    document.add_heading("Подготовка стенда", level=2)
    add_paragraph(document, "Работа выполнялась в отдельной директории ~/lab5. Были созданы каталоги keys, artifacts и code. На рисунке 1 показана готовая tmux-сессия с двумя SSH-панелями к Crypto-VM.")
    add_figure(document, SHOTS / "01-stand-ready.png", "Рисунок 1. Подготовленная tmux-сессия лабораторной работы")
    add_paragraph(document, "Исходно в системе была установлена cryptography 3.4.8, что ниже требования задания (40+). Средствами get-pip установлен pip, после чего библиотека обновлена до 51.0.1. Проверка модулей hashlib, rsa и padding прошла успешно (рисунки 2 и 3).")
    add_figure(document, SHOTS / "02-environment.png", "Рисунок 2. Проверка Python-модулей и рабочей директории")
    add_figure(document, SHOTS / "03-cryptography-version.png", "Рисунок 3. Версия cryptography 51.0.1")

    document.add_heading("Генерация ключей RSA-2048", level=2)
    add_paragraph(document, "Закрытый ключ сгенерирован командой openssl genrsa с длиной 2048 бит. Из него извлечен открытый ключ. Для закрытого ключа установлены права 600. Проверка показала 2048-битный модуль и два простых множителя (рисунок 4).")
    add_figure(document, SHOTS / "04-rsa-keys.png", "Рисунок 4. Генерация пары ключей RSA-2048")
    add_paragraph(document, "Полные тексты сгенерированных ключей приведены в приложении А. Это необходимо для воспроизводимости отчета; в реальной системе закрытый ключ не должен публиковаться.")

    document.add_heading("Шифрование и расшифрование RSA", level=2)
    add_paragraph(document, "Сообщение длиной 44 байта зашифровано открытым ключом с дополнением OAEP и SHA-256/MGF1. Для RSA-2048 с OAEP-SHA-256 максимальная длина непосредственного сообщения составляет 190 байт, поэтому выбранное сообщение укладывается в ограничение. После расшифрования выполнено побайтовое сравнение с исходным файлом.")
    add_caption(document, "Листинг 1. Команды RSA-шифрования")
    add_code_block(document, """
openssl pkeyutl -encrypt -pubin -inkey keys/rsa_public.pem \\
  -in artifacts/message.txt -out artifacts/message.enc \\
  -pkeyopt rsa_padding_mode:oaep -pkeyopt rsa_oaep_md:sha256 \\
  -pkeyopt rsa_mgf1_md:sha256
openssl pkeyutl -decrypt -inkey keys/rsa_private.pem \\
  -in artifacts/message.enc -out artifacts/message.dec \\
  -pkeyopt rsa_padding_mode:oaep -pkeyopt rsa_oaep_md:sha256 \\
  -pkeyopt rsa_mgf1_md:sha256
cmp artifacts/message.txt artifacts/message.dec
""", font_size=8.5)
    add_figure(document, SHOTS / "05-rsa-encrypt-decrypt.png", "Рисунок 5. RSA-шифрование и успешное расшифрование")
    add_caption(document, "Таблица 2. Результаты RSA-шифрования")
    add_table(document, ["Параметр", "Значение"], [
        ["Открытый текст", "44 байта"],
        ["Дополнение", "OAEP, SHA-256, MGF1-SHA-256"],
        ["Размер шифртекста", "256 байт (2048 бит)"],
        ["Размер после расшифрования", "44 байта"],
        ["Сравнение с исходником", "совпадает"],
    ], widths=[6.0, 10.2])
    ciphertext = (REMOTE / "artifacts" / "message.enc").read_bytes().hex()
    ciphertext_lines = "\n".join(ciphertext[index:index + 64] for index in range(0, len(ciphertext), 64))
    add_caption(document, "Полный шифртекст message.enc, 256 байт в hex")
    add_code_block(document, ciphertext_lines, font_size=7.8)
    add_caption(document, "Восстановленное сообщение")
    add_code_block(document, (REMOTE / "artifacts" / "message.dec").read_text(encoding="utf-8").strip(), font_size=9)
    add_paragraph(document, "Размер шифртекста всегда равен размеру модуля RSA, то есть 256 байтам. OAEP добавляет случайность: повторное шифрование одного сообщения дает разные шифртексты и не позволяет распознавать одинаковые сообщения.")

    document.add_heading("Цифровая подпись", level=2)
    add_paragraph(document, "Для файла document.txt создана detached-подпись SHA-256. Проверка исходного файла открытым ключом завершилась сообщением Verified OK. Затем первый байт файла был заменен, и проверка той же подписи завершилась ошибкой bad signature. Это подтверждает контроль целостности и подлинности.")
    add_figure(document, SHOTS / "06-signature.png", "Рисунок 6. Проверка подписи до и после изменения файла")
    add_caption(document, "Таблица 3. Результаты проверки подписи")
    add_table(document, ["Объект", "Размер", "Результат"], [
        ["Подписанный файл", "77 байт", "исходный"],
        ["Detached-подпись", "256 байт", "SHA-256 / RSA"],
        ["Проверка исходного файла", "—", "Verified OK"],
        ["Проверка измененного файла", "77 байт", "Verification failure"],
    ], widths=[7.0, 3.2, 6.0])
    add_paragraph(document, "Команда openssl dgst -sha256 -sign формирует подпись по схеме RSA PKCS#1 v1.5. Для новых протоколов предпочтительнее RSA-PSS; именно PSS использован далее при аутентификации DH.")

    document.add_heading("Хеширование и лавинный эффект", level=2)
    add_paragraph(document, "Для одного и того же файла вычислены SHA-256 и SHA3-256. Затем байт 0x4c в позиции 0 заменен на 0x4d, то есть изменен один бит. После этого хеши вычислены повторно. Оба алгоритма изменили примерно половину выходных бит, что демонстрирует лавинный эффект.")
    add_figure(document, SHOTS / "07-hash-avalanche.png", "Рисунок 7. Хеши до и после изменения одного бита")
    add_code_block(document, """
SHA-256 original:  078eed4a11f50f0b1c1768c0e179dce8271675e55d8113c1c73aaccf64523aed
SHA-256 changed:   bb613bf2476c8cba6aa3c740ccba6890395448c494611dfc81084cba2df9c2de
SHA3-256 original: 6cd929a93507f2e69128a3214a6e7a5307e70b50e99f17dba1724eea046fb7a9
SHA3-256 changed:  d35c6cb29e12b7cf88e99a6aa360c3f7d285f0014bcf677ff82eb0318f375cf6
""", font_size=7.8)
    add_caption(document, "Таблица 4. Оценка лавинного эффекта")
    add_table(document, ["Алгоритм", "Изменено бит", "Доля", "Ожидаемое поведение"], [
        ["SHA-256", "127 из 256", "49.6%", "близко к 50%"],
        ["SHA3-256", "130 из 256", "50.8%", "близко к 50%"],
    ], widths=[4.0, 4.0, 3.2, 5.0])
    add_paragraph(document, "Хеш-функция необратима, чувствительна к изменению входа и применяется для контроля целостности, подписей и формирования идентификаторов. Однако хеш сам по себе не обеспечивает подлинность: злоумышленник может заменить и файл, и его хеш. Подлинность появляется только при связывании хеша с секретом или подписью.")

    document.add_heading("Классический протокол Диффи-Хеллмана", level=2)
    add_paragraph(document, "Для наглядности выбран классический DH над стандартной группой FFDHE-2048 из OpenSSL, генератор g=2. Параметры p и g прочитаны из keys/dh_params.pem. Каждая сторона генерирует случайный секрет, вычисляет публичное значение g^x mod p, обменивается им и получает общий секрет. На рисунке 8 показана подготовка параметров, на рисунке 9 — успешный обмен.")
    add_figure(document, SHOTS / "08-dh-parameters.png", "Рисунок 8. Стандартная группа FFDHE-2048")
    add_figure(document, SHOTS / "09-dh-success.png", "Рисунок 9. Успешный обмен Диффи-Хеллмана")
    add_paragraph(document, "Секреты Алисы и Боба совпали. Для формирования сеансового ключа из общего секрета вычислен SHA-256. Отпечатки публичных значений позволяют компактно сравнивать большие числа. В реальных протоколах вместо простого SHA-256 применяют HKDF и привязывают ключ к контексту/транскрипту.")
    add_caption(document, "Таблица 5. Результаты DH-обмена")
    add_table(document, ["Проверка", "Результат"], [
        ["Группа", "FFDHE-2048, 2048 бит, g=2"],
        ["Публичные значения", "сгенерированы независимо"],
        ["Общие секреты", "совпадают"],
        ["Сеансовый ключ", "SHA-256 от общего секрета"],
        ["Статус", "успешно"],
    ], widths=[6.0, 10.2])

    document.add_heading("Атака «Человек посередине»", level=2)
    add_paragraph(document, "В модели MitM Mallory создает два независимых DH-сеанса: отдельный с Алисой и отдельный с Бобом. Алиса и Боб думают, что общаются друг с другом, но их общие секреты различаются. Mallory знает оба ключа, поэтому может расшифровать сообщение Алисы, перешифровать его ключом для Боба и передать дальше.")
    add_figure(document, SHOTS / "10-dh-mitm.png", "Рисунок 10. Успешная MitM-атака на неаутентифицированный DH")
    add_caption(document, "Таблица 6. Результаты MitM-атаки")
    add_table(document, ["Проверка", "Результат"], [
        ["Ключ Алисы совпадает с ключом Боба", "нет"],
        ["Mallory знает ключ Алисы", "да"],
        ["Mallory знает ключ Боба", "да"],
        ["Mallory прочитала сообщение", "Transfer 1000 USD to Bob"],
        ["Боб получил сообщение", "Transfer 1000 USD to Bob"],
        ["Пересылка через Mallory", "успешна"],
    ], widths=[7.0, 9.2])
    add_paragraph(document, "Уязвимость возникает не из-за слабости математики DH, а из-за отсутствия аутентификации: протокол не проверяет, кому принадлежит полученное публичное значение. Без доверенной привязки личности к ключу активный атакующий может подменить оба направления.")

    document.add_heading("Защита от MitM с помощью RSA-подписи", level=2)
    add_paragraph(document, "Для защиты каждая сторона имеет собственную пару RSA-2048, а открытые ключи считаются заранее известными и закрепленными (pinning). Публичное DH-значение подписывается RSA-PSS/SHA-256 вместе с идентификаторами отправителя и получателя. Получатель сначала проверяет подпись закрепленным ключом и только потом вычисляет общий секрет.")
    add_paragraph(document, "При попытке MitM Mallory подставляет свои DH-значения и подписывает их своим ключом. Проверка с закрепленными открытыми ключами Алисы и Боба не проходит, поэтому рукопожатие прерывается. Легитимные подписи при этом проверяются успешно, а общие секреты совпадают.")
    add_figure(document, SHOTS / "11-dh-authenticated.png", "Рисунок 11. Аутентифицированный DH блокирует MitM")
    add_caption(document, "Таблица 7. Результаты аутентифицированного DH")
    add_table(document, ["Проверка", "Результат"], [
        ["Подпись Алисы проверена Бобом", "True"],
        ["Подпись Боба проверена Алисой", "True"],
        ["Легитимные общие секреты", "совпадают"],
        ["Alice приняла ключ MitM", "False"],
        ["Bob принял ключ MitM", "False"],
        ["Рукопожатие при MitM", "ABORTED"],
    ], widths=[7.0, 9.2])
    add_paragraph(document, "Подпись должна покрывать не только ключ, но и контекст: идентификаторы сторон, направление сообщения, версию протокола и в идеале весь транскрипт рукопожатия. Иначе возможны атаки повторного использования и подмены контекста. В промышленных системах вместо ручного pinning применяют сертификаты PKI, а для DH — ECDH/X25519, HKDF и AEAD.")
    add_figure(document, SHOTS / "12-dh-code.png", "Рисунок 12. Фрагмент реализации DH на Python")

    document.add_heading("Дополнительный эксперимент: случайность OAEP", level=2)
    add_paragraph(document, "Одно и то же 44-байтное сообщение было повторно зашифровано открытым ключом RSA-OAEP. Второй шифртекст отличается от первого, но также успешно расшифровывается в исходное сообщение. Это показывает вероятностный характер OAEP и отсутствие детерминированной связи между одинаковыми открытыми текстами.")
    add_figure(document, SHOTS / "13-oaep-randomized.png", "Рисунок 13. Два разных OAEP-шифртекста одного сообщения")
    cipher1_hash = hashlib.sha256((REMOTE / "artifacts" / "message.enc").read_bytes()).hexdigest()
    cipher2_hash = hashlib.sha256((REMOTE / "artifacts" / "message2.enc").read_bytes()).hexdigest()
    add_caption(document, "Таблица 8. SHA-256 двух OAEP-шифртекстов")
    add_table(document, ["Шифртекст", "SHA-256"], [
        ["Первое шифрование", cipher1_hash],
        ["Второе шифрование", cipher2_hash],
        ["Результат", "шифртексты различаются; оба расшифрованы успешно"],
    ], widths=[4.0, 12.2], font_size=8)

    document.add_heading("Результаты", level=1)
    add_paragraph(document, "Все задания базового и продвинутого уровней выполнены. Основные результаты:")
    for item in [
        "Сгенерирована пара RSA-2048; закрытый ключ имеет права 600, открытый ключ корректно извлечен.",
        "RSA-OAEP/SHA-256 успешно зашифровал 44-байтное сообщение в 256-байтный шифртекст и восстановил его без ошибок.",
        "Detached-подпись SHA-256 подтвердила исходный файл и была отвергнута после изменения одного байта.",
        "SHA-256 и SHA3-256 изменили соответственно 127 и 130 бит из 256 после изменения одного бита входа.",
        "Классический DH на FFDHE-2048 дал одинаковые общие секреты у Алисы и Боба.",
        "MitM-атака на неаутентифицированный DH прошла успешно: Mallory получила и переслала сообщение.",
        "RSA-PSS-аутентификация DH заблокировала подмену: оба fake-ключа были отвергнуты, рукопожатие прервано.",
        "Повторное OAEP-шифрование одного сообщения дало разные шифртексты, при этом оба корректно расшифровались.",
    ]:
        add_bullet(document, item)

    document.add_heading("Ответы на контрольные вопросы", level=1)
    document.add_heading("1. На какой математической задаче основана стойкость RSA", level=2)
    add_paragraph(document, "RSA использует модуль n = p·q, где p и q — большие простые числа. Открытая экспонента e и закрытая d связаны через функцию Эйлера φ(n) или функцию Кармайкла λ(n). Стойкость основана на вычислительной сложности факторизации большого составного n и связанной RSA-задаче извлечения корня по модулю n. Для 2048-битного n неизвестен эффективный классический алгоритм факторизации, однако при недостаточной длине ключа или ошибках реализации RSA ломается. Поэтому важны OAEP для шифрования, PSS для подписей и контроль длины ключа.")
    add_paragraph(document, "RSA не следует применять для шифрования больших сообщений: максимальный размер блока мал, а вычисления дороги. На практике RSA/OAEP используют для шифрования симметричного ключа, после чего данные защищают AES-GCM или ChaCha20-Poly1305.")

    document.add_heading("2. Для чего нужна цифровая подпись и чем она отличается от шифрования", level=2)
    add_paragraph(document, "Цифровая подпись обеспечивает целостность, подлинность источника и неотказуемость: отправитель подписывает хеш сообщения закрытым ключом, а получатель проверяет подпись открытым ключом. Подпись не скрывает содержимое сообщения; она доказывает, что сообщение не изменено и создано владельцем соответствующего закрытого ключа.")
    add_paragraph(document, "При шифровании используется обратная схема: любой может зашифровать сообщение открытым ключом получателя, но расшифровать его способен только владелец закрытого ключа. Шифрование защищает конфиденциальность, подпись — целостность и авторство. Для совместного решения этих задач применяют гибридные схемы и аутентифицированное шифрование.")

    document.add_heading("3. Как MitM компрометирует классический DH", level=2)
    add_paragraph(document, "В чистом DH стороны обмениваются значениями g^a и g^b, но не проверяют, кто их отправил. Активный атакующий перехватывает оба значения и создает два собственных секрета. Алиса вычисляет ключ с Mallory, Боб — другой ключ с Mallory, а Mallory знает оба ключа и может расшифровывать, изменять и пересылать сообщения. Стороны при этом не замечают подмены, потому что математически обмен выглядит корректно.")
    add_paragraph(document, "Защита состоит в аутентификации публичных значений и транскрипта: подписи, сертификаты, предварительно закрепленные ключи или PAKE. После проверки подписи подмена Mallory не проходит, поскольку она не может создать подпись от имени Алисы или Боба без их закрытых ключей. Дополнительно нужны уникальные эфемерные ключи, привязка к контексту и аутентифицированное шифрование.")

    document.add_heading("Выводы", level=1)
    add_paragraph(document, "В лабораторной работе изучены асимметричное шифрование RSA, цифровые подписи, хеш-функции и протокол обмена ключами Диффи-Хеллмана. Эксперименты показали, что RSA-OAEP обеспечивает конфиденциальность короткого сообщения, detached-подпись обнаруживает изменение файла, а SHA-256 и SHA3-256 демонстрируют лавинный эффект.")
    add_paragraph(document, "Отдельно исследована атака MitM: неаутентифицированный DH позволяет активному атакующему установить два независимых сеанса и читать трафик. Добавление RSA-PSS-подписи к публичным DH-значениям и закрепление открытых ключей блокирует такую подмену. Практический вывод: асимметричные примитивы необходимо сочетать с аутентификацией, современными схемами дополнения и проверенными протоколами, а не реализовывать учебные схемы напрямую в production.")

    document.add_page_break()
    document.add_heading("Приложение А. Сгенерированные ключи RSA-2048", level=1)
    add_key_file(document, REMOTE / "keys" / "rsa_private.pem", "Листинг А.1. Закрытый ключ rsa_private.pem (тестовый)")
    add_key_file(document, REMOTE / "keys" / "rsa_public.pem", "Листинг А.2. Открытый ключ rsa_public.pem")

    document.add_page_break()
    document.add_heading("Приложение Б. Листинг классического DH", level=1)
    add_listing(document, BASE / "code" / "dh_demo.py", "Листинг Б.1. dh_demo.py")

    document.add_page_break()
    document.add_heading("Приложение В. Листинг MitM-атаки", level=1)
    add_listing(document, BASE / "code" / "dh_mitm_demo.py", "Листинг В.1. dh_mitm_demo.py")

    document.add_page_break()
    document.add_heading("Приложение Г. Листинг аутентифицированного DH", level=1)
    add_listing(document, BASE / "code" / "dh_auth_demo.py", "Листинг Г.1. dh_auth_demo.py")

    document.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    build_report()
