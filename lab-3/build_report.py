#!/usr/bin/env python3
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


LAB_DIR = Path(__file__).resolve().parent
ROOT_DIR = LAB_DIR.parent
TEMPLATE = ROOT_DIR / "template.docx"
OUTPUT = LAB_DIR / "otchet-lab3.docx"
ASSETS = LAB_DIR / "report_assets"


def read_text(name):
    return (LAB_DIR / name).read_text(encoding="utf-8").strip()


def set_run_font(run, name="Times New Roman", size=None, bold=None, italic=None):
    run.font.name = name
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), name)


def paragraph(text="", style="Normal", align=WD_ALIGN_PARAGRAPH.JUSTIFY,
              first_line=Cm(1.25), before=0, after=4, line=1.5, bold_lead=None):
    p = doc.add_paragraph(style=style)
    p.alignment = align
    p.paragraph_format.first_line_indent = first_line
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = line
    if bold_lead:
        r = p.add_run(bold_lead)
        set_run_font(r, size=14, bold=True)
    if text:
        r = p.add_run(text)
        set_run_font(r, size=14)
    return p


def bullet(text):
    p = doc.add_paragraph(style="List Paragraph")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(-0.55)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.5
    r = p.add_run(text)
    set_run_font(r, size=14)
    return p


def h1(text):
    p = doc.add_paragraph(text, style="Heading 1")
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    for r in p.runs:
        set_run_font(r, size=16, bold=True)
    return p


def h2(text):
    p = doc.add_paragraph(text, style="Heading 2")
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    for r in p.runs:
        set_run_font(r, size=14, bold=True)
    return p


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=70, start=90, bottom=70, end=90):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def write_cell(cell, value, bold=False, size=10.5, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(str(value))
    set_run_font(r, size=size, bold=bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    set_cell_margins(cell)


def repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    tr_pr.append(header)
    tr_pr.append(OxmlElement("w:cantSplit"))


def table(data, widths, caption, font_size=10.5):
    add_caption(caption, align=WD_ALIGN_PARAGRAPH.LEFT, italic=False, size=12, below=False)
    t = doc.add_table(rows=len(data), cols=len(data[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for row_idx, row_data in enumerate(data):
        for col_idx, value in enumerate(row_data):
            cell = t.cell(row_idx, col_idx)
            cell.width = Cm(widths[col_idx])
            write_cell(cell, value, bold=(row_idx == 0), size=font_size)
            if row_idx == 0:
                shade_cell(cell, "D9E2F3")
            elif row_idx % 2 == 0:
                shade_cell(cell, "F7F7F7")
    repeat_header(t.rows[0])
    for col_idx, width in enumerate(widths):
        t.columns[col_idx].width = Cm(width)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = 1.0
    r = spacer.add_run("")
    set_run_font(r, size=3)
    return t


def add_caption(text, align=WD_ALIGN_PARAGRAPH.CENTER, italic=True, size=11.5, below=True):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(2 if below else 4)
    p.paragraph_format.space_after = Pt(6 if below else 2)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(text)
    set_run_font(r, size=size, italic=italic)
    return p


def code_block(text, listing_caption=None, size=8.6):
    if listing_caption:
        add_caption(listing_caption, align=WD_ALIGN_PARAGRAPH.LEFT, italic=False, size=11, below=False)
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    cell = t.cell(0, 0)
    cell.width = Cm(16.3)
    shade_cell(cell, "F4F4F4")
    set_cell_margins(cell, top=90, start=120, bottom=90, end=120)
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    lines = text.rstrip("\n").split("\n")
    for idx, line in enumerate(lines):
        r = p.add_run(line)
        set_run_font(r, name="Courier New", size=size)
        if idx != len(lines) - 1:
            r.add_break()
    t.columns[0].width = Cm(16.3)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = 1.0
    r = spacer.add_run("")
    set_run_font(r, size=3)
    return t


def figure(filename, caption, width=12.0):
    path = ASSETS / filename
    if not path.exists():
        raise FileNotFoundError(path)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(path), width=Cm(width))
    add_caption(caption)


def prepare_document():
    doc = Document(TEMPLATE)
    body = doc.element.body
    children = list(body.iterchildren())
    for element in children[32:-1]:
        body.remove(element)
    doc.paragraphs[7].runs[0].text = "ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ №3"
    title = doc.paragraphs[10]
    title.text = "Анализ журналов событий и основы обнаружения вторжений"
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in title.runs:
        set_run_font(r, size=14)
    date_p = doc.paragraphs[30]
    date_p.runs[0].text = "17.12.2026"
    for r in date_p.runs[1:]:
        r.text = ""
        set_run_font(r, size=12)
    return doc


doc = prepare_document()

h1("Цели и задачи")
paragraph(
    "Цель работы — изучить методы централизованного сбора и анализа журналов, освоить "
    "защиту SSH от brute-force атак средствами Fail2ban и познакомиться с принципами работы "
    "сетевых и хостовых систем обнаружения вторжений."
)
paragraph("Для достижения цели были поставлены следующие задачи:", bold_lead="")
for item in [
    "1. Развернуть трёхузловой стенд lab3-net и проверить связность всех ВМ.",
    "2. Организовать централизованный приём журналов на IDS/Log-Server через rsyslog.",
    "3. Настроить отправку журналов Target-Server на сервер .30.10.",
    "4. Настроить Fail2ban для защиты SSH от перебора паролей.",
    "5. Разработать собственный фильтр и jail для обращений к закрытым веб-портам.",
    "6. Проанализировать журналы с помощью grep, awk и средств Fail2ban.",
    "7. Развернуть Suricata в режиме IDS и написать правило обнаружения Nmap FIN-сканирования.",
    "8. Сгенерировать тестовую атаку и зафиксировать срабатывание IDS.",
    "9. Сформировать отчёт со скриншотами, конфигурациями, логами и выводами.",
]:
    bullet(item)
paragraph(
    "Работа выполнялась только в изолированном стенде lab3-net. Атаки направлялись "
    "исключительно на собственные тестовые виртуальные машины."
)


h1("Описание стенда")
paragraph(
    "Стенд состоит из трёх виртуальных машин VirtualBox, подключённых к внутренней сети "
    "lab3-net 192.168.30.0/24. IDS/Log-Server принимает журналы и анализирует трафик, "
    "Target-Server предоставляет SSH и Apache, Attacker-VM генерирует тестовые подключения. "
    "Host-only интерфейс используется для административного SSH-доступа с основного компьютера."
)
table(
    [
        ["Параметр", "IDS/Log-Server", "Target-Server", "Attacker-VM"],
        ["ОС", "Ubuntu 22.04.5 LTS", "Ubuntu 22.04.5 LTS", "Kali GNU/Linux Rolling 2026.3"],
        ["Роль", "Сбор логов, Fail2ban, Suricata", "SSH и Apache", "Hydra, Nmap, генерация атак"],
        ["IP в lab3-net", "192.168.30.10", "192.168.30.20", "192.168.30.30"],
        ["IP для SSH с хоста", "192.168.56.10", "192.168.56.20", "192.168.56.30"],
        ["Интерфейс lab3-net", "enp0s9", "enp0s9", "eth2"],
        ["Ресурсы", "2 vCPU, 2048 MB", "2 vCPU, 2048 MB", "2 vCPU, 2048 MB"],
    ],
    [3.7, 4.2, 4.2, 4.2],
    "Таблица 1. Спецификация узлов lab3-net",
)
paragraph(
    "Все ВМ доступны по SSH с хоста, пользователь g3m имеет вход по ключу и sudo без "
    "запроса пароля. Начальное состояние стенда и адресация всех интерфейсов показаны на рисунке 1."
)
figure("01-stand-ready.png", "Рисунок 1. Исходное состояние трёх узлов lab3-net", width=16.3)


h1("Ход выполнения")
h2("1. Централизованный сбор журналов rsyslog")
paragraph(
    "На IDS/Log-Server rsyslog переведён в режим сетевого приёмника. Одновременно включены "
    "UDP и TCP на порту 514: UDP используется Target-Server, TCP оставлен для диагностики и "
    "проверки доставки. Конфигурация проверена встроенным валидатором rsyslogd."
)
code_block(read_text("rsyslog-server.conf"), "Листинг 1. Приём журналов на IDS/Log-Server")
code_block(
    "sudo rsyslogd -N1\n"
    "sudo systemctl restart rsyslog\n"
    "sudo ss -lunpt | grep ':514'",
    "Листинг 2. Проверка и запуск сетевого приёмника",
)
paragraph(
    "На Target-Server создан файл /etc/rsyslog.d/50-remote.conf. Директива *.* отправляет "
    "все журналы, включая auth.log, на 192.168.30.10 по UDP. После перезапуска rsyslog "
    "сервис активен, а тестовые сообщения появились в центральном журнале IDS."
)
code_block(read_text("rsyslog-target.conf"), "Листинг 3. Отправка журналов с Target-Server")
figure("13-rsyslog-listener-ids.png", "Рисунок 2. Сетевой приёмник rsyslog на IDS", width=12.0)
figure("14-rsyslog-target.png", "Рисунок 3. Настройка отправки журналов на Target-Server", width=12.0)
paragraph(
    "Проверка central-auth-sample.log подтвердила, что записи Target-Server приходят на IDS. "
    "В журнале присутствуют имя удалённого узла, sshd, события pam_unix и записи sudo. "
    "Это означает, что централизация работает не только для тестового сообщения, но и для "
    "реальных событий аутентификации."
)
figure("02-central-log-ids.png", "Рисунок 4. Записи Target-Server в центральном журнале IDS", width=12.0)
figure("03-services-target.png", "Рисунок 5. SSH, Apache и отправка журналов на Target-Server", width=12.0)


h2("2. Защита SSH средствами Fail2ban")
paragraph(
    "На Target-Server установлен Fail2ban 0.11.2. В jail.local заданы единые параметры "
    "реагирования: три неудачные попытки в течение десяти минут приводят к блокировке на "
    "десять минут. Для SSH используется штатный фильтр sshd и журнал /var/log/auth.log."
)
code_block(read_text("fail2ban-jail.local"), "Листинг 4. Конфигурация Fail2ban")
code_block(
    "sudo fail2ban-client -t\n"
    "sudo systemctl restart fail2ban\n"
    "sudo fail2ban-client status sshd",
    "Листинг 5. Проверка конфигурации и статуса SSH-jail",
)
figure("15-fail2ban-config-target.png", "Рисунок 6. Конфигурация jail.local и фильтра webscan", width=12.0)
figure("04-fail2ban-status-target.png", "Рисунок 7. Активные jail и правила блокировки iptables", width=12.0)


h2("3. Пользовательский фильтр для закрытых веб-портов")
paragraph(
    "Для дополнительного задания выбран сценарий обращения к закрытым веб-портам 8080, "
    "8081 и 8443. На Target-Server правило iptables записывает SYN-пакеты в kern.log с "
    "префиксом WEBSCAN. Fail2ban читает этот журнал и сопоставляет строки с регулярным "
    "выражением, извлекая адрес источника через шаблон <HOST>."
)
code_block(read_text("fail2ban-webscan.conf"), "Листинг 6. Фильтр webscan")
code_block(
    "sudo iptables -I INPUT 1 -p tcp -m multiport \\\n"
    "  --dports 8080,8081,8443 -m limit --limit 30/min \\\n"
    "  -j LOG --log-prefix 'WEBSCAN: '",
    "Листинг 7. Журналирование обращений к закрытым веб-портам",
)
paragraph(
    "С Attacker-VM выполнены две серии подключений netcat к трём закрытым портам. "
    "Fail2ban обнаружил пять совпадений, добавил цепочку f2b-webscan и заблокировал "
    "192.168.30.30. Проверка fail2ban-regex подтвердила пять совпавших строк из 576."
)
figure("07-webscan-target.png", "Рисунок 8. Срабатывание webscan и блокировка Attacker-VM", width=12.0)
figure("08-webscan-regex-target.png", "Рисунок 9. Проверка регулярного выражения webscan", width=12.0)


h2("4. Анализ журналов с помощью grep и awk")
paragraph(
    "После демонстрации перебора паролей центральный журнал проанализирован командами grep "
    "и awk. Из строк sshd извлекается адрес после слова from, после чего выполняется "
    "группировка sort | uniq -c. Дополнительно подсчитано количество срабатываний "
    "пользовательского правила Suricata."
)
code_block(
    "sudo grep -E 'Target-Server sshd\\[[0-9]+\\]: Failed password' /var/log/auth.log\n"
    "sudo grep -E 'Target-Server sshd\\[[0-9]+\\]: Failed password' /var/log/auth.log \\\n"
    "  | awk '{for(i=1;i<=NF;i++) if($i==\"from\") print $(i+1)}' \\\n"
    "  | sort | uniq -c | sort -nr\n"
    "sudo grep -c 'LAB3 Nmap FIN Scan' /var/log/suricata/fast.log",
    "Листинг 8. Разбор журналов и подсчёт событий",
)
table(
    [
        ["Показатель", "Значение", "Источник"],
        ["Неудачные SSH-аутентификации", "7", "Центральный auth.log на IDS"],
        ["IP источника перебора", "192.168.30.30", "Attacker-VM"],
        ["Блокировки SSH", "2 эпизода", "fail2ban sshd"],
        ["Совпадения webscan", "5", "fail2ban-regex и kern.log"],
        ["Срабатывания Suricata", "2", "fast.log"],
    ],
    [7.0, 4.0, 5.0],
    "Таблица 2. Результаты анализа журналов",
)
figure("17-log-analysis-ids.png", "Рисунок 10. Итоговый подсчёт событий на IDS", width=12.0)


h2("5. Настройка Suricata и собственное правило IDS")
paragraph(
    "Suricata 6.0.4 запущена в режиме IDS на лабораторном интерфейсе enp0s9. В конфигурации "
    "HOME_NET ограничен 192.168.30.0/24, EXTERNAL_NET задан как отрицание HOME_NET, а "
    "пользовательский файл local.rules подключён к основному набору правил. Полный внешний набор "
    "содержит 53 655 сигнатур и успешно загружается."
)
code_block(read_text("suricata-config-snippets.txt"), "Листинг 9. Основные параметры Suricata")
code_block(read_text("suricata-local.rules"), "Листинг 10. Собственное правило IDS")
paragraph(
    "Правило alert tcp ищет TCP-пакеты с установленным только флагом FIN. Порог type both "
    "считает пять событий за десять секунд отдельно для каждого источника и формирует одно "
    "alert-событие. Это снижает число ложных срабатываний на одиночные штатные FIN-пакеты, "
    "но уверенно обнаруживает FIN-сканирование диапазона портов."
)
code_block(
    "sudo suricata -T -c /etc/suricata/suricata.yaml -i enp0s9\n"
    "sudo systemctl enable --now suricata\n"
    "sudo systemctl is-active suricata\n"
    "sudo nmap -sF -p 1-100 192.168.30.20 192.168.30.10\n"
    "sudo tail -n 10 /var/log/suricata/fast.log",
    "Листинг 11. Проверка IDS, FIN-сканирование и просмотр alert",
)
figure("16-suricata-config-ids.png", "Рисунок 11. Конфигурация Suricata и собственное правило", width=12.0)
figure("05-suricata-alert-ids.png", "Рисунок 12. Срабатывание сигнатуры LAB3 Nmap FIN Scan", width=12.0)
figure("06-suricata-scan-kali.png", "Рисунок 13. FIN-сканирование с Attacker-VM", width=12.0)


h2("6. Демонстрация SSH brute-force и реакция Fail2ban")
paragraph(
    "На Target-Server создан тестовый пользователь user с паролем, известным в изолированном "
    "стенде. PasswordAuthentication включён, чтобы Hydra могла выполнить перебор. С Kali "
    "запущен словарь из восьми неверных паролей с двумя параллельными задачами. После "
    "третьей неудачной попытки Fail2ban добавил блокировку 192.168.30.30 на 22/tcp."
)
code_block(
    "printf '%s\\n' wrong1 wrong2 wrong3 wrong4 wrong5 wrong6 wrong7 wrong8 \\\n"
    "  > /tmp/lab3-passwords.txt\n"
    "hydra -I -l user -P /tmp/lab3-passwords.txt -t 2 -V \\\n"
    "  -f ssh://192.168.30.20",
    "Листинг 12. Тестовый перебор паролей Hydra",
)
figure("09-hydra-kali.png", "Рисунок 14. Попытки SSH-аутентификации Hydra", width=12.0)
figure("10-hydra-status-target.png", "Рисунок 15. Блокировка Attacker-VM в SSH-jail", width=12.0)
paragraph(
    "После бана повторное подключение netcat к 22/tcp получило Connection refused, хотя "
    "Apache продолжал отвечать. Это подтверждает избирательную блокировку SSH-порта. "
    "Всего в центральном журнале зафиксировано семь неудачных SSH-аутентификаций с одного "
    "адреса. Для сохранения работоспособности стенда блокировка затем снята командой "
    "fail2ban-client set sshd unbanip, после чего SSH снова доступен."
)
figure("11-block-kali.png", "Рисунок 16. Отказ SSH после срабатывания Fail2ban", width=11.0)
figure("12-block-status-target.png", "Рисунок 17. Активная блокировка 192.168.30.30", width=12.0)


h2("7. Финальная проверка стенда")
paragraph(
    "В завершение проверены активность rsyslog и Suricata, состояние обоих jail, отсутствие "
    "текущих блокировок после теста и доступность Target-Server с Attacker-VM. Стенд оставлен "
    "в рабочем состоянии; при необходимости блокировки можно повторно включить, не меняя "
    "конфигурацию."
)
figure("18-final-recovery.png", "Рисунок 18. Финальное состояние трёх виртуальных машин", width=16.3)


h1("Результаты")
paragraph(
    "На IDS/Log-Server настроен приём журналов rsyslog по UDP и TCP 514. Записи Target-Server "
    "поступают в /var/log/auth.log и /var/log/syslog с сохранением имени узла, процесса, "
    "пользователя и адреса источника. Это подтверждено тестовыми сообщениями и событиями "
    "SSH-аутентификации."
)
paragraph(
    "Fail2ban защищает SSH: после трёх неудачных попыток адрес Attacker-VM блокируется через "
    "цепочку iptables. Дополнительный пользовательский jail webscan обнаружил пять обращений "
    "к закрытым портам 8080/8081/8443 и заблокировал источник. Регулярное выражение проверено "
    "командой fail2ban-regex."
)
paragraph(
    "Suricata работает в режиме IDS на enp0s9, использует HOME_NET 192.168.30.0/24 и "
    "пользовательское правило sid 1000001. Два FIN-сканирования с Kali вызвали alert-события "
    "\"LAB3 Nmap FIN Scan\" в fast.log и eve.json. Все базовые и продвинутые задания выполнены, "
    "конфигурации и журналы сохранены в каталоге lab-3."
)


h1("Ответы на контрольные вопросы")
p = paragraph("", first_line=Cm(1.25))
r = p.add_run("Вопрос 1. В чём разница между HIDS и NIDS?")
set_run_font(r, size=14, bold=True)
paragraph(
    "HIDS (Host-based Intrusion Detection System) устанавливается на защищаемый узел и "
    "наблюдает локальные события: журналы, системные вызовы, изменения файлов, учётных "
    "записей и целостности конфигурации. HIDS видит контекст конкретного хоста и способен "
    "обнаружить локальную эскалацию привилегий или изменение файлов, но требует агента и "
    "не видит трафик других узлов. NIDS (Network-based IDS) подключается к сегменту через "
    "SPAN, TAP или зеркалирование и анализирует сетевые пакеты. NIDS обнаруживает сканы, "
    "эксплойты и подозрительные протоколы, но не видит локальные файлы и ограничен при "
    "шифровании трафика. На практике HIDS и NIDS дополняют друг друга: в данной работе "
    "Suricata выполняет роль NIDS, а Fail2ban можно рассматривать как средство хостового "
    "мониторинга и автоматического реагирования."
)
p = paragraph("", first_line=Cm(1.25))
r = p.add_run("Вопрос 2. Как работает Fail2ban и какие механизмы ОС он использует для блокировки?")
set_run_font(r, size=14, bold=True)
paragraph(
    "Fail2ban не перехватывает трафик непрерывно: он читает журналы из файлового источника, "
    "journald или systemd и применяет к строкам регулярные выражения фильтра. "
    "Для каждого адреса ведётся счётчик неудачных событий в окне findtime. Когда число "
    "достигает maxretry, срабатывает action: обычно создаётся временное правило iptables, "
    "nftables или firewalld, блокирующее адрес на bantime. По истечении срока правило "
    "удаляется. В работе использованы фильтр sshd для auth.log и собственный фильтр webscan "
    "для kern.log; обе блокировки реализованы цепочками f2b-sshd и f2b-webscan."
)
p = paragraph("", first_line=Cm(1.25))
r = p.add_run("Вопрос 3. Какие типы детектирования используются в IDS?")
set_run_font(r, size=14, bold=True)
paragraph(
    "Сигнатурное детектирование сравнивает трафик или события с известными шаблонами: "
    "содержимым полезной нагрузки, последовательностями протокола, флагами TCP или регулярными "
    "выражениями. Оно точно обнаруживает известные атаки и даёт мало ложных срабатываний, "
    "но не видит новые угрозы без обновления правил. Аномальное детектирование строит "
    "базовый профиль нормального поведения и сообщает об отклонениях; оно способно найти "
    "неизвестную активность, но часто ошибается при изменении легитимной нагрузки. "
    "Эвристическое детектирование использует правила подозрительного поведения и "
    "статистические признаки, занимая промежуточное положение. Современные IDS обычно "
    "комбинируют все три подхода. В лабораторной работе применено сигнатурное правило "
    "Suricata для TCP FIN-сканирования и пороговое ограничение частоты."
)


h1("Выводы")
paragraph(
    "В ходе лабораторной работы построен трёхузловой стенд и освоены основные компоненты "
    "обнаружения вторжений. rsyslog обеспечил централизованный сбор событий Target-Server "
    "на IDS, Fail2ban автоматически заблокировал SSH brute-force и обращения к закрытым "
    "веб-портам, а собственный фильтр был проверен на реальном журнале."
)
paragraph(
    "Suricata в режиме IDS обнаружила Nmap FIN-сканирование благодаря написанной сигнатуре. "
    "Практический результат показывает, что эффективная защита строится из нескольких "
    "уровней: централизованные журналы, корреляция и подсчёт событий, автоматическая "
    "блокировка источника и сетевая IDS. Все задания выполнены, стенд оставлен "
    "работоспособным, а конфигурации и доказательства сохранены в lab-3."
)

doc.core_properties.title = "Отчет по лабораторной работе №3. Анализ журналов событий и основы обнаружения вторжений"
doc.core_properties.subject = "rsyslog, Fail2ban, Suricata и анализ событий безопасности"
doc.save(OUTPUT)
print(OUTPUT)
