#!/usr/bin/env python3
from copy import deepcopy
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
OUTPUT = LAB_DIR / "otchet-lab2.docx"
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
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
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


def write_cell(cell, value, bold=False, size=11, align=WD_ALIGN_PARAGRAPH.LEFT):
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
    cant_split = OxmlElement("w:cantSplit")
    tr_pr.append(cant_split)


def table(data, widths, caption, header=True, font_size=10.5):
    add_caption(caption, align=WD_ALIGN_PARAGRAPH.LEFT, italic=False, size=12, below=False)
    t = doc.add_table(rows=len(data), cols=len(data[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for row_idx, row_data in enumerate(data):
        row = t.rows[row_idx]
        for col_idx, value in enumerate(row_data):
            cell = row.cells[col_idx]
            cell.width = Cm(widths[col_idx])
            write_cell(cell, value, bold=(header and row_idx == 0), size=font_size)
            if header and row_idx == 0:
                shade_cell(cell, "D9E2F3")
            elif row_idx % 2 == 0:
                shade_cell(cell, "F7F7F7")
    if header:
        repeat_header(t.rows[0])
    for col_idx, width in enumerate(widths):
        t.columns[col_idx].width = Cm(width)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run("")
    set_run_font(r, size=2)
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


def code_block(text, listing_caption=None):
    if listing_caption:
        add_caption(listing_caption, align=WD_ALIGN_PARAGRAPH.LEFT, italic=False, size=11, below=False)
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    cell = t.cell(0, 0)
    cell.width = Cm(16.3)
    shade_cell(cell, "F4F4F4")
    set_cell_margins(cell, top=100, start=120, bottom=100, end=120)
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
        set_run_font(r, name="Courier New", size=8.8)
        if idx != len(lines) - 1:
            r.add_break()
    t.columns[0].width = Cm(16.3)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = 1.0
    r = spacer.add_run("")
    set_run_font(r, size=3)
    return t


def figure(filename, caption):
    path = ASSETS / filename
    if not path.exists():
        raise FileNotFoundError(path)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(path), width=Cm(16.0))
    add_caption(caption, size=11.5, below=True)


def prepare_document():
    doc = Document(TEMPLATE)
    body = doc.element.body
    children = list(body.iterchildren())
    sect_pr = children[-1]
    for element in children[32:-1]:
        body.remove(element)

    doc.paragraphs[7].runs[0].text = "ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ №2"
    title = doc.paragraphs[10]
    title.text = "Основы сетевой защиты"
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in title.runs:
        set_run_font(r, size=14)
    date_p = doc.paragraphs[30]
    date_p.runs[0].text = "17.12.2026"
    for r in date_p.runs[1:]:
        r.text = ""
        set_run_font(r, size=12)
    return doc, body, sect_pr


doc, body, sect_pr = prepare_document()


h1("Цели и задачи")
paragraph(
    "Цель работы — освоить методы активной и пассивной сетевой разведки, "
    "проанализировать уязвимые сетевые службы, настроить пакетную фильтрацию "
    "iptables и организовать защиту локального сегмента от ARP spoofing."
)
paragraph("Для достижения цели были поставлены следующие задачи:", bold_lead="")
for item in [
    "1. Развернуть изолированный стенд из двух виртуальных машин и проверить сетевую связность.",
    "2. Выполнить сканирование сети, определить активные узлы, открытые порты и версии служб.",
    "3. Разработать и применить правила iptables для блокировки FTP и Telnet.",
    "4. Проверить фильтрацию с помощью netcat и повторного сканирования nmap.",
    "5. Организовать мониторинг ARP-таблицы средствами arp-scan и arpwatch.",
    "6. Захватить и проанализировать ARP-трафик, выявить признаки подмены MAC-адреса.",
    "7. Настроить статические ARP-записи на обоих узлах.",
    "8. Разработать скрипт обнаружения изменения MAC-адреса с записью события в syslog.",
    "9. Оформить результаты, ответить на контрольные вопросы и сформулировать выводы.",
]:
    bullet(item)

paragraph(
    "Все работы проводились только в изолированном сегменте lab2-net; "
    "сканирование и имитация ARP-подмены выполнялись исключительно против собственной "
    "тестовой виртуальной машины."
)


h1("Описание стенда")
paragraph(
    "Стенд моделирует небольшой локальный сегмент, в котором Analyst-VM выполняет роль "
    "узла анализа, а Victim-VM содержит намеренно уязвимые службы FTP и Telnet. "
    "Виртуальные машины подключены к внутренней сети lab2-net 192.168.20.0/24. "
    "Дополнительные интерфейсы используются для NAT и служебного host-only подключения, "
    "поэтому при настройке firewall лабораторный интерфейс учитывался отдельно."
)
table(
    [
        ["Параметр", "Analyst-VM", "Victim-VM"],
        ["Операционная система", "Ubuntu 22.04.5 LTS", "Alpine Linux 3.19.9"],
        ["Роль", "Атакующий/аналитик", "Цель с уязвимыми службами"],
        ["IP-адрес в lab2-net", "192.168.20.10/24", "192.168.20.20/24"],
        ["Лабораторный интерфейс", "enp0s9", "eth2"],
        ["MAC-адрес лабораторного интерфейса", "08:00:27:69:13:91", "08:00:27:c2:0b:0c"],
        ["Ресурсы", "2 vCPU, 2048 MB RAM", "1 vCPU, 512 MB RAM"],
        ["Используемое ПО", "nmap, iptables, arp-scan, arpwatch, tshark, Python 3, Scapy", "vsftpd (21/tcp), BusyBox telnetd (23/tcp), sshd (22/tcp)"],
        ["Сеть", "lab2-net, 192.168.20.0/24", "lab2-net, 192.168.20.0/24"],
    ],
    [4.3, 6.1, 6.0],
    "Таблица 1. Спецификация виртуальных машин",
)
paragraph(
    "Доступ к узлам осуществлялся по SSH. На Alpine для административных команд "
    "использовался sudo; пароль вводился вручную владельцем стенда. "
    "Для наглядности работа велась в двух соседних окнах терминала: слева Analyst-VM, "
    "справа Victim-VM, а состояние стенда фиксировалось скриншотами."
)


h1("Ход выполнения")
h2("1. Подготовка Analyst-VM и проверка стенда")
paragraph(
    "На Analyst-VM были установлены средства сканирования, фильтрации, захвата и анализа "
    "трафика. Пользователь добавлен в группу wireshark, чтобы dumpcap и Wireshark могли "
    "работать с сетевым интерфейсом без постоянного запуска от суперпользователя. "
    "После изменения членства в группе требуется повторный вход в сеанс."
)
code_block(
    "sudo apt update\n"
    "sudo apt install -y nmap iptables arp-scan arpwatch tcpdump wireshark \\\n"
    "    netcat-openbsd iputils-arping python3-scapy\n"
    "sudo usermod -aG wireshark g3m\n"
    "id g3m\n"
    "getcap /usr/bin/dumpcap",
    "Листинг 1. Установка инструментов и настройка доступа к захвату трафика",
)
paragraph(
    "Проверка показала, что dumpcap имеет необходимые capabilities для захвата пакетов. "
    "Членство пользователя в группе wireshark подтверждено командой id."
)
figure("02-wireshark-group.png", "Рисунок 1. Проверка членства пользователя в группе wireshark")

paragraph(
    "Связность узлов проверена эхо-запросами, после чего выполнен поиск активных хостов "
    "в пределах /24. Найденные адреса .10 и .20 соответствуют аналитическому узлу и цели."
)
code_block(
    "ping -c 3 192.168.20.20\n"
    "nmap -sn 192.168.20.0/24 -oN nmap_hosts.txt\n"
    "cat nmap_hosts.txt",
    "Листинг 2. Проверка связности и обнаружение активных узлов",
)
paragraph(
    "Результат nmap: обнаружено два активных хоста — linux (192.168.20.10) и "
    "192.168.20.20; время отклика в локальном сегменте составило менее миллисекунды."
)
figure("03-stand-ping-nmap-hosts.png", "Рисунок 2. Проверка связности и обнаружение активных хостов")


h2("2. Сканирование портов и определение версий служб")
paragraph(
    "Для выявления уязвимых служб выполнено сканирование портов 21 и 23 с определением "
    "версий. Флаг -sV отправляет дополнительные пробы и анализирует баннеры служб, "
    "поэтому позволяет отличить FTP и Telnet от других протоколов и получить сведения "
    "о программном обеспечении."
)
code_block(
    "nmap -sV -p 21,23 -oN nmap_services.txt 192.168.20.20\n"
    "cat nmap_services.txt",
    "Листинг 3. Сканирование уязвимых служб",
)
table(
    [
        ["Порт", "Состояние", "Служба", "Версия/баннер", "Оценка"],
        ["21/tcp", "open", "ftp", "vsftpd (Misconfigured)", "Передача данных и учётных данных FTP без шифрования"],
        ["23/tcp", "open", "telnet", "BusyBox telnetd", "Удалённое администрирование без шифрования"],
    ],
    [2.0, 2.2, 2.2, 4.5, 5.5],
    "Таблица 2. Результаты сканирования Victim-VM",
)
paragraph(
    "Обе службы представляют риск: FTP и Telnet передают данные, включая аутентификационную "
    "информацию, в открытом виде. Для стенда они оставлены запущенными, чтобы проверить "
    "блокировку на уровне сетевого фильтра, а не за счёт остановки демонов."
)
figure("04-nmap-services-open.png", "Рисунок 3. Открытые порты 21/tcp и 23/tcp до применения фильтра")

paragraph(
    "Дополнительно сформирован перечень ARP-соседей лабораторного интерфейса. "
    "Команда arp-scan отправляет широковещательные ARP-запросы и показывает соответствие "
    "IP-адресов и MAC-адресов, что полезно для формирования исходного эталона перед мониторингом."
)
code_block(
    "sudo arp-scan -I enp0s9 --localnet",
    "Листинг 4. Инвентаризация ARP-соседей",
)
paragraph(
    "В сегменте обнаружены два ожидаемых узла: 192.168.20.10 с MAC 08:00:27:69:13:91 "
    "и 192.168.20.20 с MAC 08:00:27:c2:0b:0c. Эти значения далее использовались как эталон."
)
figure("05-arp-scan.png", "Рисунок 4. Результат arp-scan для сегмента lab2-net")


h2("3. Настройка пакетного фильтра iptables")
paragraph(
    "Политика Victim-VM построена по принципу default deny: входящий и транзитный трафик "
    "по умолчанию отбрасывается, разрешаются только необходимые служебные соединения. "
    "Перед изменением исходное состояние сохранено в victim_iptables_before.rules, что "
    "позволяет восстановить стенд. Правила оформлены в виде воспроизводимого скрипта."
)
code_block(read_text("firewall-victim.sh"), "Листинг 5. Скрипт firewall-victim.sh")
paragraph(
    "Правила для FTP и Telnet сначала записывают событие в системный журнал с ограничением "
    "частоты, а затем отвергают пакет с TCP RST. Ограничение 5/min защищает журнал от "
    "переполнения при попытках массового подключения. Правило LOG не завершает обработку, "
    "поэтому за ним обязательно следует REJECT."
)
table(
    [
        ["№", "Правило iptables", "Назначение и комментарий"],
        ["1", "iptables -F", "Очистка ранее заданных правил filter до применения политики"],
        ["2", "iptables -P INPUT DROP", "Запрет любого входящего трафика, не разрешённого явно"],
        ["3", "iptables -P FORWARD DROP", "Запрет транзитного трафика: узел не является маршрутизатором"],
        ["4", "iptables -P OUTPUT ACCEPT", "Исходящие соединения Victim-VM не ограничиваются"],
        ["5", "iptables -A INPUT -i lo -j ACCEPT", "Разрешение локального loopback-трафика"],
        ["6", "iptables -A INPUT -m conntrack --ctstate ESTABLISHED,RELATED -j ACCEPT", "Разрешение ответов и связанных соединений, уже установленных узлом"],
        ["7", "iptables -A INPUT -i eth1 -p tcp --dport 22 -j ACCEPT", "SSH для служебного host-only интерфейса"],
        ["8", "iptables -A INPUT -i eth2 -p tcp --dport 22 -j ACCEPT", "SSH для лабораторного интерфейса eth2"],
        ["9", "iptables -A INPUT -p icmp --icmp-type echo-request -j ACCEPT", "Разрешение ping для диагностики стенда"],
        ["10", "iptables -A INPUT -p tcp --dport 21 -m limit --limit 5/min -j LOG --log-prefix 'FTP-BLOCK: '", "Ограниченная запись попыток доступа к FTP"],
        ["11", "iptables -A INPUT -p tcp --dport 21 -j REJECT --reject-with tcp-reset", "Блокировка FTP с немедленным TCP RST"],
        ["12", "iptables -A INPUT -p tcp --dport 23 -m limit --limit 5/min -j LOG --log-prefix 'TELNET-BLOCK: '", "Ограниченная запись попыток доступа к Telnet"],
        ["13", "iptables -A INPUT -p tcp --dport 23 -j REJECT --reject-with tcp-reset", "Блокировка Telnet с немедленным TCP RST"],
    ],
    [0.9, 9.1, 6.4],
    "Таблица 3. Правила фильтрации и их назначение",
)
paragraph(
    "После применения скрипта выполнен iptables-save. Сохранённый набор подтверждает "
    "политики DROP и порядок правил; итоговая конфигурация находится в "
    "victim_iptables_final.rules."
)
code_block(
    "sudo sh firewall-victim.sh\n"
    "sudo iptables-save | tee victim_iptables_final.rules",
    "Листинг 6. Применение и сохранение правил",
)
figure("06-iptables-applied.png", "Рисунок 5. Применённые правила iptables на Victim-VM")


h2("4. Проверка работы фильтра")
paragraph(
    "Работоспособность фильтра проверена с Analyst-VM. Для портов 21 и 23 netcat должен "
    "получить отказ, а SSH-соединение должно оставаться доступным. Повторное сканирование "
    "nmap подтверждает состояние портов с внешней стороны."
)
code_block(
    "nc -vz -w 2 192.168.20.20 21\n"
    "nc -vz -w 2 192.168.20.20 23\n"
    "nc -vz -w 2 192.168.20.20 22\n"
    "nmap -Pn -p 21,22,23 192.168.20.20",
    "Листинг 7. Проверка блокировки и доступности SSH",
)
table(
    [
        ["Порт", "До фильтра", "После фильтра", "Интерпретация"],
        ["21/tcp FTP", "open", "closed / Connection refused", "Пакеты отвергаются, доступ к vsftpd отсутствует"],
        ["23/tcp Telnet", "open", "closed / Connection refused", "Пакеты отвергаются, доступ к telnetd отсутствует"],
        ["22/tcp SSH", "open", "open", "Служебный доступ сохранён"],
    ],
    [3.1, 3.0, 4.6, 5.7],
    "Таблица 4. Сравнение состояния портов до и после фильтрации",
)
paragraph(
    "Важно, что ss -lntp на самой Victim-VM по-прежнему показывает слушающие сокеты 21 и 23: "
    "демоны не останавливались. Однако снаружи подключение получить нельзя, поскольку "
    "пакеты блокируются правилами INPUT до обработки прикладной службой. Это подтверждает "
    "работу именно сетевого фильтра. Повторный nmap показывает closed, так как REJECT "
    "возвращает TCP RST."
)
figure("07-blocked-ports.png", "Рисунок 6. Отказ подключения к 21/23 и успешная проверка SSH")


h2("5. Мониторинг ARP: arp-scan и arpwatch")
paragraph(
    "Для постоянного наблюдения за локальным сегментом запущен arpwatch на интерфейсе "
    "enp0s9. Он отслеживает новые станции и изменения привязки Ethernet-адресов. "
    "Дополнительно arp-scan применялся для ручной инвентаризации соседей."
)
code_block(
    "sudo arp-scan -I enp0s9 --localnet\n"
    "sudo systemctl enable --now arpwatch@enp0s9\n"
    "sudo journalctl -u arpwatch@enp0s9 -n 20 --no-pager",
    "Листинг 8. Запуск мониторинга ARP",
)
paragraph(
    "В журнале появились записи new station для 192.168.20.10 и 192.168.20.20 с ожидаемыми "
    "MAC-адресами. Это исходное нормальное состояние сегмента. При последующей имитации "
    "подмены arpwatch зафиксировал изменение: для IP 192.168.20.20 адрес "
    "08:00:27:c2:0b:0c был заменён на 08:00:27:69:13:91."
)
figure("08-arpwatch.png", "Рисунок 7. Запуск arpwatch и журнал обнаруженных станций")


h2("6. Анализ ARP-трафика и имитация ARP Spoofing")
paragraph(
    "Захват выполнялся tshark — консольным компонентом Wireshark, который использует те же "
    "диссекторы и механизм libpcap. Это позволяет документировать результаты в командной "
    "строке и применять тот же фильтр arp, который используется в графическом интерфейсе. Фильтр оставляет только "
    "ARP-кадры. Сначала записан обычный обмен, затем — серия поддельных gratuitous ARP, "
    "отправленных скриптом Scapy от имени узла-аналитика."
)
code_block(read_text("arp_spoof_demo.py"), "Листинг 9. Скрипт arp_spoof_demo.py")
code_block(
    "sudo tshark -i enp0s9 -f arp -w arp.pcapng\n"
    "tshark -r arp.pcapng -Y arp -V\n"
    "sudo python3 arp_spoof_demo.py\n"
    "sudo tshark -i enp0s9 -f arp -w arp_spoof.pcapng",
    "Листинг 10. Захват нормального и поддельного ARP-трафика",
)
paragraph(
    "В захвате нормального обмена видны ARP-запрос и корректный ARP-ответ: узел 192.168.20.10 "
    "запрашивает MAC для 192.168.20.20, а ответ приходит от настоящего адреса "
    "08:00:27:c2:0b:0c. В захвате с подменой повторяются (в эксперименте — три раза) ARP-ответы, где для "
    "192.168.20.20 указан MAC 08:00:27:69:13:91, принадлежащий Analyst-VM. "
    "Признаки атаки: gratuitous ARP без предварительного запроса, многократная повторяемость "
    "и несоответствие MAC-адреса ранее известному значению."
)
figure("09-tshark-arp.png", "Рисунок 8. Нормальный ARP-обмен в захваченном трафике")
figure("10-tshark-arp-spoof.png", "Рисунок 9. Поддельные gratuitous ARP с MAC-адресом Analyst-VM")
paragraph(
    "arpwatch независимо обнаружил аномалию и записал событие changed ethernet address. "
    "Это демонстрирует ценность пассивного мониторинга: подмена видна не только вручную "
    "в анализаторе трафика, но и автоматически по журналу."
)
figure("11-arpwatch-alert.png", "Рисунок 10. Предупреждение arpwatch об изменении MAC-адреса")


h2("7. Статические ARP-записи")
paragraph(
    "Для защиты критичных узлов настроены постоянные ARP-записи. На Analyst-VM адрес "
    "Victim-VM должен всегда соответствовать 08:00:27:c2:0b:0c, а на Victim-VM адрес "
    "Analyst-VM — 08:00:27:69:13:91. Флаг nud permanent запрещает автоматическое "
    "перезаписывание записи ответом, полученным из сети."
)
code_block(
    "sudo ip neigh replace 192.168.20.20 dev enp0s9 \\\n"
    "    lladdr 08:00:27:c2:0b:0c nud permanent\n"
    "ip neigh show 192.168.20.20",
    "Листинг 11. Статическая ARP-запись на Analyst-VM",
)
figure("12-static-arp-ubuntu.png", "Рисунок 11. Постоянная ARP-запись на Analyst-VM")
code_block(
    "sudo ip neigh replace 192.168.20.10 dev eth2 \\\n"
    "    lladdr 08:00:27:69:13:91 nud permanent\n"
    "ip neigh show 192.168.20.10",
    "Листинг 12. Статическая ARP-запись на Victim-VM",
)
figure("13-static-arp-alpine.png", "Рисунок 12. Постоянная ARP-запись на Victim-VM")
paragraph(
    "Статические записи исключают подмену для известной пары IP–MAC, но требуют "
    "сопровождения при изменении оборудования или адресов. Поэтому они применяются как "
    "дополнительная мера вместе с мониторингом и сегментацией, а не как единственная защита."
)


h2("8. Скрипт обнаружения изменения MAC-адреса")
paragraph(
    "Разработан Python-скрипт arp_monitor.py. Он получает соседей через ip -j neigh show, "
    "сохраняет эталонное состояние в JSON и при последующих проверках сравнивает MAC для "
    "каждого известного IP. Событие выводится в stdout и syslog с идентификатором "
    "arp-monitor. Код возврата 1 при обнаружении изменения позволяет использовать скрипт "
    "в cron или systemd. Неполные и неудавшиеся записи игнорируются."
)
code_block(read_text("arp_monitor.py"), "Листинг 13. Полный текст arp_monitor.py")
figure("14-arp-monitor-script.png", "Рисунок 13. Листинг и запуск скрипта arp_monitor.py")
paragraph(
    "Сначала создан эталон по текущей ARP-таблице. Затем для проверки реакции временно "
    "удалена статическая запись, после чего в таблицу внесено поддельное соответствие "
    "192.168.20.20 → 02:de:ad:be:ef:01. Очередная проверка обнаружила расхождение. "
    "После теста статическая запись восстановлена, эталон обновлён."
)
code_block(
    "sudo python3 arp_monitor.py --interface enp0s9 --baseline\n"
    "sudo python3 arp_monitor.py --interface enp0s9 --once\n"
    "tail -n 5 arp_monitor.log",
    "Листинг 14. Создание эталона и проверка изменений",
)
figure("15-arp-monitor-baseline.png", "Рисунок 14. Создание исходного состояния ARP-таблицы")
code_block(
    "Dec 17 14:23:16 linux arp-monitor[45687]: MAC change detected: "
    "ip=192.168.20.20 old=08:00:27:c2:0b:0c new=02:de:ad:be:ef:01 iface=enp0s9",
    "Листинг 15. Запись монитора об обнаруженной подмене",
)
figure("16-arp-monitor-alert.png", "Рисунок 15. Срабатывание монитора при изменении MAC-адреса")
paragraph(
    "После завершения проверки на обоих узлах восстановлены постоянные ARP-записи. "
    "Финальное состояние подтверждает, что стенд оставлен в защищённой конфигурации: "
    "подмена не сохраняется в ARP-таблице, а монитор продолжает фиксировать отклонения."
)
figure("17-arp-final-state.png", "Рисунок 16. Финальное состояние статических ARP-записей")


h1("Результаты")
paragraph(
    "В ходе лабораторной работы развёрнут и проверен изолированный стенд lab2-net из двух "
    "виртуальных машин. Средствами nmap обнаружены два активных хоста, а на Victim-VM — "
    "открытые порты 21/tcp (vsftpd) и 23/tcp (BusyBox telnetd), относящиеся к службам "
    "с открытой передачей данных."
)
paragraph(
    "На Victim-VM применена политика default deny с явным разрешением loopback, "
    "ESTABLISHED/RELATED, SSH и диагностического ICMP. Доступ к FTP и Telnet заблокирован "
    "правилами LOG+REJECT; проверка netcat и nmap показала closed для 21/23 и open для 22. "
    "Службы при этом остались запущенными, что доказывает фильтрацию на сетевом уровне, "
    "а не остановку приложений."
)
paragraph(
    "Для канального уровня настроены arp-scan, arpwatch и собственный монитор. Захваты "
    "tshark содержат нормальный ARP-обмен и серию поддельных gratuitous ARP. arpwatch "
    "зафиксировал изменение MAC для 192.168.20.20, а arp_monitor.py обнаружил подмену и "
    "записал предупреждение в stdout и syslog. Статические ARP-записи на обоих узлах "
    "восстановлены и находятся в состоянии PERMANENT."
)
paragraph(
    "Все обязательные результаты задания получены, исходные данные, команды, выводы, "
    "листинги и скриншоты сохранены в каталоге lab-2. Стенд оставлен работоспособным."
)


h1("Ответы на контрольные вопросы")
p = paragraph("", first_line=Cm(1.25))
r = p.add_run("Вопрос 1. Какие типы сканирования использует Nmap (SYN, Connect, UDP) и в чём их разница?")
set_run_font(r, size=14, bold=True)
paragraph(
    "SYN-сканирование (-sS) называют half-open: Nmap отправляет SYN, получает SYN/ACK при "
    "открытом порту и завершает попытку RST, не устанавливая полное TCP-соединение. Такой "
    "метод быстрее и менее заметен в журналах приложений, но требует права отправлять "
    "сырые пакеты. Connect-сканирование (-sT) использует системный connect(): выполняется "
    "полное трёхэтапное рукопожатие, затем соединение закрывается. Оно работает без "
    "специальных привилегий, но легче фиксируется службами и журналами. UDP-сканирование "
    "(-sU) не имеет рукопожатия: Nmap отправляет UDP-датаграмму и ждёт ответа или ICMP "
    "port unreachable. Отсутствие ответа часто означает open|filtered, поэтому результат "
    "сложнее интерпретировать, а сканирование медленнее."
)
p = paragraph("", first_line=Cm(1.25))
r = p.add_run("Вопрос 2. Почему протокол ARP уязвим и как работает атака ARP Spoofing?")
set_run_font(r, size=14, bold=True)
paragraph(
    "ARP не имеет аутентификации и не поддерживает состояние соединения: любой узел "
    "широковещательного сегмента может отправить ARP-ответ, даже если запроса не было. "
    "Получатель обычно принимает новое соответствие IP–MAC и обновляет кэш. При ARP "
    "Spoofing атакующий рассылает поддельные ответы, в которых закрепляет свой MAC за "
    "IP-адресом жертвы или шлюза. После этого трафик направляется на MAC атакующего, что "
    "позволяет организовать man-in-the-middle, перенаправление, перехват или отказ в "
    "обслуживании. Признаки — неожиданное изменение MAC, частые gratuitous ARP и дублирование "
    "адресов. Меры защиты: статические ARP-записи, arpwatch и аналогичный мониторинг, "
    "Dynamic ARP Inspection на коммутаторе, сегментация и шифрование прикладного трафика."
)
p = paragraph("", first_line=Cm(1.25))
r = p.add_run("Вопрос 3. В чём отличие пакетного фильтра (iptables) от межсетевого экрана с состоянием (Stateful Firewall)?")
set_run_font(r, size=14, bold=True)
paragraph(
    "Классический пакетный фильтр рассматривает каждый пакет независимо и принимает решение "
    "только по его заголовкам: интерфейсу, адресам, протоколу и портам. Он не знает, "
    "является ли пакет частью уже разрешённого соединения, поэтому для обратного трафика "
    "приходится либо открывать широкие правила, либо описывать оба направления. Stateful "
    "Firewall ведёт таблицу соединений (conntrack) и различает NEW, ESTABLISHED, RELATED и "
    "INVALID. Достаточно разрешить новое исходящее соединение, а ответные пакеты пропускать "
    "по статусу ESTABLISHED; связанные соединения обрабатываются через RELATED. Это точнее "
    "и безопаснее, но требует памяти и вычислительных ресурсов. В iptables состояние "
    "включается модулем conntrack, поэтому конкретная конфигурация iptables может работать "
    "как stateful firewall."
)


h1("Выводы")
paragraph(
    "В лабораторной работе освоены активная и пассивная сетевая разведка, анализ уязвимых "
    "служб, настройка пакетной фильтрации и защита от ARP Spoofing. Сканирование nmap "
    "позволило обнаружить активные узлы и определить, что на Victim-VM доступны FTP и "
    "Telnet с открытой передачей данных. Правила iptables с политикой default deny "
    "заблокировали порты 21 и 23, сохранив SSH и диагностический ICMP; проверка netcat и "
    "повторное сканирование подтвердили результат."
)
paragraph(
    "Исследование ARP-трафика показало, что протокол не аутентифицирует ответы и поэтому "
    "допускает подмену привязки IP–MAC. arpwatch и разработанный arp_monitor.py обнаружили "
    "изменение MAC-адреса, а статические ARP-записи предотвратили его сохранение в кэше. "
    "Практический вывод: для защиты локального сегмента нужна комбинация мониторинга, "
    "статических или контролируемых привязок, сегментации и шифрования; одного средства "
    "недостаточно. Все задания выполнены, стенд оставлен в рабочем состоянии."
)


doc.core_properties.title = "Отчет по лабораторной работе №2. Основы сетевой защиты"
doc.core_properties.subject = "Сетевая разведка, iptables и защита от ARP Spoofing"
doc.save(OUTPUT)
print(OUTPUT)
