#!/usr/bin/env python3
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

sys.path.insert(0, "/home/g3m/info-protection/lab-5/code")
import build_report as base


BASE = Path("/home/g3m/info-protection/lab-8")
TEMPLATE = BASE.parent / "template.docx"
OUTPUT = BASE / "otchet-lab8.docx"
SHOTS = BASE / "shots"
CODE = BASE / "code"
ASSETS = BASE / "report_assets"


def add_page_number_footer(document):
    section = document.sections[0]
    section.different_first_page_header_footer = True

    for footer in (section.footer, section.first_page_footer, section.even_page_footer):
        footer.is_linked_to_previous = False
        for paragraph in footer.paragraphs:
            for child in list(paragraph._p):
                if child.tag != qn("w:pPr"):
                    paragraph._p.remove(child)

    paragraph = section.footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    for element, text in ((begin, None), (instr, None), (separate, None), (None, "1"), (end, None)):
        run = paragraph.add_run(text or "")
        base.set_run_font(run, 10)
        if element is not None:
            run._r.append(element)


def add_title_page(document):
    for _ in range(4):
        document.add_paragraph().paragraph_format.line_spacing = 1.0

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    base.set_run_font(paragraph.add_run("ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ №8"), size=18, bold=True)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    base.set_run_font(paragraph.add_run("по предмету «Защита информации»"), size=14, bold=True, italic=True)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    base.set_run_font(paragraph.add_run("на тему:"), size=14)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    base.set_run_font(paragraph.add_run("Атаки на TCP-сессии: RST Injection и Session Hijacking"), size=16, bold=True)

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
        base.set_run_font(paragraph.add_run(text), size=12, bold=bold)

    for text in (
        "09.03.01 Информатика и вычислительная техника, Виртуальные технологии и дизайн",
        "(БИВТ-ВТД-23)",
    ):
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.first_line_indent = Cm(1.25)
        paragraph.paragraph_format.line_spacing = 1.0
        base.set_run_font(paragraph.add_run(text), size=12)

    for _ in range(5):
        document.add_paragraph().paragraph_format.line_spacing = 1.0

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    base.set_run_font(paragraph.add_run("18.12.2026"), size=12)
    document.add_page_break()


def build_report():
    document = Document(TEMPLATE)
    base.clear_body(document)
    base.configure_styles(document)
    add_page_number_footer(document)
    document.core_properties.title = "Отчет по лабораторной работе №8. Атаки на TCP-сессии"
    document.core_properties.author = "Тюриков Д.Е., Дудорова Е.А."

    add_title_page(document)

    document.add_heading("Цели и задачи", level=1)
    base.add_paragraph(document, [
        ("Цель работы: ", True),
        (
            "освоить методы перехвата и модификации установленных TCP-соединений, "
            "понять роль номеров последовательностей и механизмов надёжности доставки, "
            "а также практически проверить RST Injection и Session Hijacking в изолированном стенде.",
            False,
        ),
    ])
    base.add_paragraph(document, [("Задачи:", True)], indent=False)
    for task in [
        "Развернуть Docker-сеть mitm-net с клиентом, Telnet-сервером и атакующим контейнером.",
        "Установить Telnet-сессию и перехватить её трафик средствами tcpdump/tshark.",
        "Определить IP-адреса, порты, номера SEQ/ACK и полезную нагрузку TCP-сегментов.",
        "Реализовать на Scapy отправку поддельного RST от имени сервера.",
        "Проверить отрицательный контроль: RST с неверным SEQ не должен разрывать сессию.",
        "Отправить корректный RST и зафиксировать завершение соединения.",
        "Реализовать Session Hijacking: вычислить следующий SEQ клиента и внедрить команду touch /tmp/hacked.txt.",
        "Подтвердить выполнение команды на сервере и проанализировать рассинхронизацию легитимного клиента.",
        "Оформить отчёт со скриншотами, pcap-файлами, таблицами и полными листингами.",
    ]:
        base.add_bullet(document, task)
    base.add_paragraph(document, "Все действия выполнялись только в изолированной Docker-сети 172.20.0.0/16. Внешняя сеть и чужие узлы не затрагивались.")

    document.add_heading("Описание стенда", level=1)
    base.add_paragraph(document, "Стенд повторяет топологию задания: три контейнера в одной bridge-сети. Клиент и сервер работают на Alpine Linux, атакующий — на Ubuntu. Telnet выбран намеренно: протокол передаёт данные и управляющие последовательности в открытом виде, поэтому после перехвата трафика можно вычислить актуальные SEQ/ACK и сформировать инъекцию.")
    base.add_caption(document, "Таблица 1. Параметры лабораторного стенда")
    base.add_table(document, ["Параметр", "Значение"], [
        ["Гипервизор", "VirtualBox"],
        ["Виртуальная машина", "server-vm, Ubuntu 22.04.5 LTS"],
        ["Сетевой адрес ВМ", "192.168.56.10 (SSH)"],
        ["Docker-сеть", "mitm-net, 172.20.0.0/16"],
        ["tcp-client", "172.20.0.2, Alpine, busybox-extras"],
        ["tcp-server", "172.20.0.3, Alpine, telnetd на TCP/23"],
        ["attacker", "172.20.0.4, Ubuntu, Scapy 2.7.01"],
        ["Инструменты", "Docker 29.1.3, tcpdump 4.99.1, TShark 3.6.2"],
        ["Рабочая директория", "~/lab8"],
        ["Артефакты", "session.pcap, rst_injection.pcap, hijack.pcap, desync.pcap"],
    ], widths=[5.2, 11.0])
    base.add_paragraph(document, "В контейнере tcp-server пакет openbsd-inetd из методических указаний уже отсутствует в актуальном Alpine. Поэтому Telnet поднят через busybox-extras командой telnetd -F -l /bin/sh. Это не меняет модель атаки: сервер по-прежнему принимает TCP/23 и запускает shell для подключившегося клиента.")

    document.add_heading("Ход выполнения", level=1)
    document.add_heading("Подготовка стенда", level=2)
    base.add_paragraph(document, "Сначала проверены версии Docker, tcpdump, TShark и Scapy, затем создана отдельная сеть и три контейнера. Для наглядности работа велась в tmux с тремя равными панелями CLIENT, SERVER и ATTACKER. Это позволяет видеть команды и результаты одновременно.")
    base.add_figure(document, SHOTS / "00-panels.png", "Рисунок 1. Три панели tmux для клиента, сервера и атакующего", width_cm=16.0)
    base.add_figure(document, SHOTS / "01-tools.png", "Рисунок 2. Проверка Docker, tcpdump, TShark и Scapy", width_cm=16.0)
    base.add_paragraph(document, "Контейнеры запущены в сети mitm-net с фиксированными адресами. Проверка показала, что клиент видит TCP/23 сервера и может установить Telnet-сессию. На рисунке 3 приведены имена, состояния и адреса контейнеров; на рисунке 4 — активная сессия и корневой shell на сервере.")
    base.add_figure(document, SHOTS / "02-stand.png", "Рисунок 3. Состояние контейнеров и IP-адреса стенда", width_cm=16.0)
    base.add_figure(document, SHOTS / "03-telnet-session.png", "Рисунок 4. Установленная Telnet-сессия между клиентом и сервером", width_cm=16.0)

    document.add_heading("ARP-MITM и перехват TCP-сессии", level=2)
    base.add_paragraph(document, "Docker bridge не отдаёт атакующему чужой unicast-трафик, поэтому одного tcpdump в контейнере attacker недостаточно. Для перехвата выполнена ARP-инъекция: клиенту сообщалось, что IP сервера принадлежит MAC атакующего, а серверу — что IP клиента принадлежит тому же MAC. После включения net.ipv4.ip_forward=1 пакеты проходили через атакующего, и tcpdump видел оба направления.")
    base.add_figure(document, SHOTS / "04-arp-mitm.png", "Рисунок 5. Таблицы соседей клиента и сервера указывают на MAC атакующего", width_cm=16.0)
    base.add_paragraph(document, "Был записан файл session.pcap. В нём видны SYN, SYN-ACK, клиентский порт 53926, серверный порт 23, номера SEQ/ACK и полезная нагрузка Telnet. Дублирование строк в выводе — артефакт захвата на bridge-интерфейсе; для анализа использованы уникальные TCP-сегменты.")
    base.add_figure(document, SHOTS / "05-seq-ack.png", "Рисунок 6. Поля SEQ/ACK и длины сегментов в session.pcap", width_cm=16.0)
    base.add_caption(document, "Таблица 2. Ключевые сегменты установленной сессии")
    base.add_table(document, ["Событие", "Направление", "SEQ", "ACK", "Длина"], [
        ["SYN клиента", "172.20.0.2:53926 → 172.20.0.3:23", "2121988869", "0", "0"],
        ["SYN-ACK сервера", "172.20.0.3:23 → 172.20.0.2:53926", "3352268797", "2121988870", "0"],
        ["Команда клиента", "172.20.0.2:53926 → 172.20.0.3:23", "2121988891", "3352268823", "7"],
        ["Ответ сервера", "172.20.0.3:23 → 172.20.0.2:53926", "3352268824", "2121988930", "205"],
        ["Следующая команда", "172.20.0.2:53926 → 172.20.0.3:23", "2121988930", "3352269029", "7"],
    ], widths=[4.0, 7.1, 2.3, 2.3, 1.8], font_size=9)
    base.add_paragraph(document, "TCP использует SEQ для указания позиции первого байта сегмента в потоке и ACK для подтверждения следующего ожидаемого байта. Поэтому для корректной инъекции недостаточно знать только IP-адреса и порты: нужно захватить актуальный SEQ и учитывать длину уже переданных данных.")

    document.add_heading("Базовый уровень. RST Injection", level=2)
    base.add_paragraph(document, "Скрипт rst_inject.py в течение короткого окна слушает оба направления TCP/23, сохраняет последние значения SEQ и длины полезной нагрузки, затем отправляет клиенту пакет от имени сервера. При корректном номере используется RST+ACK с SEQ, равным следующему ожидаемому байту сервера. При отрицательном контроле SEQ смещается на 1 000 000, чтобы пакет оказался вне окна получателя.")
    base.add_caption(document, "Листинг 1. Ключевой фрагмент RST Injection")
    base.add_code_block(document, """
client_next = (client_seq + client_len) & 0xFFFFFFFF
server_next = (server_seq + server_len) & 0xFFFFFFFF
rst_seq = (server_next - bad_seq_offset) & 0xFFFFFFFF
flags = "RA" if bad_seq_offset == 0 else "R"

packet = IP(src=server, dst=client) / TCP(
    sport=23, dport=client_sport, flags=flags,
    seq=rst_seq, ack=client_next, window=502)
send(packet, verbose=False)
""", font_size=8.8)
    base.add_paragraph(document, "Сначала был проверен отрицательный контроль: RST с SEQ=3351269213 при ожидаемом 3352269213 не разорвал соединение, и клиент продолжил работу. Это подтверждает, что TCP проверяет попадание RST в допустимое окно, а не только IP-адреса и порты.")
    base.add_figure(document, SHOTS / "06-rst-wrong-seq.png", "Рисунок 7. RST с неверным SEQ не разрывает Telnet-сессию", width_cm=16.0)
    base.add_paragraph(document, "После этого отправлен корректный RST+ACK: SEQ=3352269256, ACK=2121989078. Клиент получил EOF, а в панели CLIENT появилось сообщение EOF on read from foreign host. В pcap rst_injection.pcap зафиксирован один RST-пакет с флагами 0x0014.")
    base.add_figure(document, SHOTS / "07-rst-valid.png", "Рисунок 8. Корректный RST+ACK завершает сессию", width_cm=16.0)
    base.add_caption(document, "Таблица 3. Результаты RST-инъекции")
    base.add_table(document, ["Параметр", "Неверный SEQ", "Корректный SEQ"], [
        ["SEQ в пакете", "3351269213", "3352269256"],
        ["ACK", "2121989051", "2121989078"],
        ["Флаги", "R", "RA (0x0014)"],
        ["Реакция клиента", "сессия продолжила работу", "EOF, сессия закрыта"],
    ], widths=[5.0, 5.5, 5.5], font_size=10)

    document.add_heading("Продвинутый уровень. Session Hijacking", level=2)
    base.add_paragraph(document, "После повторного подключения клиента был запущен hijack_inject.py. Скрипт дождался обмена в обе стороны, вычислил следующий SEQ клиента (3598278872) и следующий ACK сервера (1669124157), затем отправил от имени клиента PSH+ACK с командой touch /tmp/hacked.txt и переводом строки. Сервер принял сегмент как продолжение существующего потока и выполнил команду.")
    base.add_caption(document, "Листинг 2. Ключевой фрагмент Session Hijacking")
    base.add_code_block(document, """
client_next = (client_seq + client_len) & 0xFFFFFFFF
server_next = (server_seq + server_len) & 0xFFFFFFFF
payload = b"touch /tmp/hacked.txt\\r\\n"

packet = IP(src=client, dst=server) / TCP(
    sport=client_sport, dport=23, flags="PA",
    seq=client_next, ack=server_next, window=64240) / Raw(load=payload)
send(packet, verbose=False)
""", font_size=8.8)
    base.add_figure(document, SHOTS / "08-hijack-proof.png", "Рисунок 9. Поддельный PSH+ACK и созданный на сервере файл /tmp/hacked.txt", width_cm=16.0)
    base.add_paragraph(document, "В hijack.pcap присутствует сегмент 172.20.0.2:36238 → 172.20.0.3:23 с флагами 0x0018 (PSH+ACK), SEQ=3598278872, ACK=1669124157 и длиной 23 байта. Шестнадцатеричная нагрузка 746f756368202f746d702f6861636b65642e7478740d0a соответствует строке touch /tmp/hacked.txt. Проверка на сервере показала файл с правами root:root.")
    base.add_paragraph(document, "Легитимный клиент не знал о вставленных 23 байтах. Когда он отправил следующую команду, она содержала старый SEQ=3598278872, тогда как сервер уже ожидал 3598278897. Сервер подтверждал ACK=3598278897, но клиент продолжал повторять старый сегмент; поток перешёл в состояние рассинхронизации. Это видно на рисунке 10 и в desync.pcap.")
    base.add_figure(document, SHOTS / "09-desync.png", "Рисунок 10. Рассинхронизация: клиент повторяет старый SEQ, сервер ожидает следующий", width_cm=16.0)
    base.add_caption(document, "Таблица 4. Параметры успешной инъекции и рассинхронизации")
    base.add_table(document, ["Событие", "SEQ", "ACK", "Результат"], [
        ["Инъекция PSH+ACK", "3598278872", "1669124157", "команда выполнена"],
        ["Следующий пакет клиента", "3598278872", "1669124157", "старый номер"],
        ["ACK сервера", "1669124188", "3598278897", "ожидается 3598278897"],
        ["Состояние клиента", "повтор старого SEQ", "—", "сессия не синхронизирована"],
    ], widths=[5.7, 3.1, 3.2, 4.0], font_size=10)
    base.add_paragraph(document, "Для защиты от подобных атак необходимо применять шифрование и аутентификацию канала (SSH, TLS), не передавать управляющие команды в открытом виде, ограничивать доступ к сегменту сети и использовать средства обнаружения ARP-spoofing. RST-фильтрация и случайные начальные SEQ снижают вероятность слепой инъекции, но не заменяют криптографическую защиту.")

    document.add_heading("Контрольные вопросы", level=1)
    document.add_heading("1. Какую функцию выполняют флаги RST и PSH в TCP?", level=2)
    base.add_paragraph(document, "RST немедленно сбрасывает соединение и сообщает, что дальнейшая передача в этом контексте невозможна. Он применяется при отказе от соединения, обращении к закрытому порту или обнаружении недопустимого сегмента. PSH указывает получателю, что данные нужно как можно быстрее передать приложению, не ожидая заполнения буфера. В Telnet PSH часто сопровождает интерактивные команды и ответы.")
    document.add_heading("2. Что такое номера последовательностей и как они обеспечивают надёжность?", level=2)
    base.add_paragraph(document, "Sequence Number задаёт позицию первого байта сегмента в байтовом потоке, а Acknowledgment Number — следующий байт, который получатель ожидает от другой стороны. Получатель проверяет попадание сегмента в окно, отбрасывает дубликаты, собирает данные по порядку и подтверждает принятое. Повторная передача по таймеру и выборочные подтверждения позволяют восстановить потери. Начальные SEQ выбираются случайно, чтобы затруднить подделку сегментов.")
    document.add_heading("3. Почему Telnet и HTTP без TLS уязвимы к Session Hijacking?", level=2)
    base.add_paragraph(document, "Оба протокола не защищают содержимое и метаданные соединения криптографически. Злоумышленник, находящийся на пути трафика, видит номера SEQ/ACK, порты и полезную нагрузку, может предсказать следующий номер и вставить свой сегмент. Без TLS/SSH нет аутентификации целостности потока и привязки данных к ключу, поэтому получатель не отличает легитимный сегмент от поддельного, если тот находится в допустимом окне.")

    document.add_heading("Выводы", level=1)
    base.add_paragraph(document, "В работе развёрнут изолированный стенд из трёх Docker-контейнеров и установлена Telnet-сессия. Через ARP-MITM и tcpdump перехвачен поток, определены порты и актуальные SEQ/ACK. Показано, что RST с неверным номером игнорируется, а корректный RST+ACK завершает соединение.")
    base.add_paragraph(document, "На продвинутом уровне вычислен следующий SEQ клиента и внедрён PSH+ACK с командой touch /tmp/hacked.txt. Сервер выполнил команду, что подтверждено файлом /tmp/hacked.txt. Последующая команда легитимного клиента использовала старый SEQ и вызвала рассинхронизацию потока.")
    base.add_paragraph(document, "Практический вывод: целостность TCP-соединения не является аутентификацией приложения. Для защиты нужны SSH/TLS, сегментация сети, контроль ARP, ограничение прав Telnet-сервисов и мониторинг аномальных RST/повторных SEQ.")
    base.add_paragraph(document, "Все pcap-файлы и текстовые выгрузки сохранены в каталоге report_assets. После проверки отчёта контейнеры и сеть стенда удаляются; система возвращается в исходное состояние.")

    document.add_page_break()
    document.add_heading("Приложения", level=1)
    document.add_heading("Приложение А. Полный исходный код ARP-MITM", level=2)
    base.add_listing(document, CODE / "arp_mitm.py", "Листинг А.1. arp_mitm.py", font_size=7.2)
    document.add_heading("Приложение Б. Полный исходный код RST Injection", level=2)
    base.add_listing(document, CODE / "rst_inject.py", "Листинг Б.1. rst_inject.py", font_size=7.2)
    document.add_heading("Приложение В. Полный исходный код Session Hijacking", level=2)
    base.add_listing(document, CODE / "hijack_inject.py", "Листинг В.1. hijack_inject.py", font_size=7.2)
    document.add_heading("Приложение Г. Ключевые поля pcap", level=2)
    base.add_caption(document, "Листинг Г.1. session_evidence.txt")
    base.add_code_block(document, (ASSETS / "session_evidence.txt").read_text(encoding="utf-8")[:7000], font_size=6.7)
    base.add_caption(document, "Листинг Г.2. rst_evidence.txt и hijack_evidence.txt")
    evidence = (ASSETS / "rst_evidence.txt").read_text(encoding="utf-8").strip() + "\n\n" + (ASSETS / "hijack_evidence.txt").read_text(encoding="utf-8")[:5000]
    base.add_code_block(document, evidence, font_size=6.6)
    base.add_caption(document, "Листинг Г.3. desync_evidence.txt")
    base.add_code_block(document, (ASSETS / "desync_evidence.txt").read_text(encoding="utf-8").strip(), font_size=6.7)
    base.add_paragraph(document, "Полные бинарные дампы: report_assets/session.pcap, rst_injection.pcap, hijack.pcap и desync.pcap. Их можно открыть в Wireshark и отфильтровать по tcp.flags.reset==1 или tcp.len>0.")

    document.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    build_report()
