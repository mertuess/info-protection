#!/usr/bin/env python3
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

sys.path.insert(0, "/home/g3m/info-protection/lab-5/code")
import build_report as base


BASE = Path("/home/g3m/info-protection/lab-6")
OUTPUT = BASE / "otchet-lab6.docx"
SHOTS = BASE / "shots"
ASSETS = BASE / "report_assets"


def add_title_page(document):
    for _ in range(4):
        document.add_paragraph().paragraph_format.line_spacing = 1.0

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    base.set_run_font(paragraph.add_run("ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ №6"), size=18, bold=True)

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
    base.set_run_font(paragraph.add_run("Инфраструктура открытых ключей (PKI) и протокол TLS"), size=16, bold=True)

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


def add_figure(document, filename, caption, width_cm=16.2):
    base.add_figure(document, filename, caption, width_cm=width_cm)


def build_report():
    document = Document(base.TEMPLATE)
    base.clear_body(document)
    base.configure_styles(document)
    base.add_page_number_footer(document)
    document.core_properties.title = "Отчет по лабораторной работе №6. Инфраструктура открытых ключей и TLS"
    document.core_properties.author = "Тюриков Д.Е., Дудорова Е.А."

    add_title_page(document)

    document.add_heading("Цели и задачи", level=1)
    base.add_paragraph(document, [
        ("Цель работы: ", True),
        ("изучить механизмы выпуска, проверки и отзыва цифровых сертификатов, архитектуру центров сертификации и применение протокола TLS для защиты транспортного уровня.", False),
    ])
    base.add_paragraph(document, [("Задачи:", True)], indent=False)
    for task in [
        "Развернуть двухузловой стенд Server-VM и Client-VM с изолированной внутренней сетью.",
        "Создать корневой и промежуточный центры сертификации с корректными расширениями X.509.",
        "Выпустить серверный сертификат с SAN и сформировать полную цепочку certificate chain.",
        "Настроить Nginx на HTTPS с TLS 1.2/1.3, HTTP-to-HTTPS redirect и HSTS.",
        "Добавить Root CA в доверенное хранилище клиентской ОС и проверить HTTPS без отключения проверки.",
        "Настроить mutual TLS и проверить доступ с клиентским сертификатом и без него.",
        "Реализовать отзыв через CRL и подтвердить отказ отозванному сертификату.",
        "Перехватить и разобрать рукопожатия TLS 1.2 и TLS 1.3 в Wireshark, включая ECDHE и Finished.",
        "Оформить отчёт с командами, конфигурацией, скриншотами, аннотациями и выводами.",
    ]:
        base.add_bullet(document, task)
    base.add_paragraph(document, "Все ключи и сертификаты являются тестовыми. Закрытые ключи хранились с правами 600 и в отчёт не включались.")

    document.add_heading("Описание стенда", level=1)
    base.add_paragraph(document, "Стенд состоит из двух виртуальных машин Ubuntu 22.04. Server-VM выполняет роль веб-сервера Nginx и центра сертификации, Client-VM используется для проверки HTTPS, mTLS и анализа трафика. Для SSH применялась host-only сеть VirtualBox 192.168.56.0/24, а для прикладного взаимодействия — отдельная внутренняя сеть 192.168.60.0/24.")
    base.add_caption(document, "Таблица 1. Параметры лабораторного стенда")
    base.add_table(document, ["Компонент", "Значение"], [
        ["Гипервизор", "VirtualBox"],
        ["Server-VM", "Ubuntu 22.04 Server, 192.168.56.10; внутренний адрес 192.168.60.10"],
        ["Client-VM", "Ubuntu 22.04, 192.168.56.20; внутренний адрес 192.168.60.20"],
        ["Внутренняя сеть", "lab6-net, 192.168.60.0/24"],
        ["Сервер", "Nginx 1.18.0, OpenSSL 3.0.2"],
        ["Клиент", "curl 7.81.0, Wireshark/tshark 3.6.2, Xvfb, ImageMagick"],
        ["Доверие", "Root CA установлен в /usr/local/share/ca-certificates"],
    ], widths=[4.8, 11.4], font_size=10.5)
    base.add_paragraph(document, "В задании топология обозначена как 10.0.60.0/24. При развёртывании использована сеть 192.168.60.0/24: номер лабораторной работы сохранён в третьем октете, а адреса узлов .10 и .20 соответствуют схеме. Это изменение не влияет на логику PKI, TLS и mTLS.")
    add_figure(document, SHOTS / "01-network-ready.png", "Рисунок 1. Адресация и связность Server-VM и Client-VM")

    document.add_heading("Подготовка программного обеспечения", level=1)
    base.add_paragraph(document, "На Server-VM установлены Nginx и OpenSSL, на Client-VM — Wireshark, tshark, curl и средства виртуального дисплея. Для работы HTTPS открыты порты 80 и 443.")
    base.add_code_block(document, """sudo apt update
sudo apt install -y nginx openssl
sudo ufw allow 'Nginx Full'
sudo ufw reload

# Client-VM
sudo apt install -y wireshark curl tshark xvfb imagemagick xdotool
echo 'export SSLKEYLOGFILE=~/sslkeys.log' >> ~/.bashrc""", font_size=8.4)
    add_figure(document, SHOTS / "02-tools-ca-dirs.png", "Рисунок 2. Установленные инструменты и структура каталогов CA")

    document.add_heading("Базовый уровень. Создание PKI и HTTPS", level=1)
    document.add_heading("1. Корневой центр сертификации", level=2)
    base.add_paragraph(document, "Корневой CA создан как самоподписанный сертификат RSA-4096 сроком на 10 лет. В расширениях заданы критичные Basic Constraints CA:TRUE, pathlen:1 и Key Usage keyCertSign, cRLSign. Ограничение pathlen:1 разрешает выпустить только один уровень промежуточных CA.")
    base.add_caption(document, "Листинг 1. Создание Root CA")
    base.add_code_block(document, """mkdir -p ~/lab6/ca/{root,intermediate}/{certs,private,newcerts}
touch ~/lab6/ca/root/index.txt ~/lab6/ca/intermediate/index.txt
echo 1000 > ~/lab6/ca/root/serial
echo 1000 > ~/lab6/ca/intermediate/serial
echo 1000 > ~/lab6/ca/root/crlnumber
echo 2000 > ~/lab6/ca/intermediate/crlnumber

cd ~/lab6
openssl genrsa -out ca/root/private/root.key 4096
chmod 600 ca/root/private/root.key
openssl req -new -x509 -key ca/root/private/root.key -sha256 -days 3650 \\
  -config ca/root/root-openssl.cnf -extensions v3_ca -out ca/root/root.crt""", font_size=8.2)
    base.add_paragraph(document, "Проверка показывает субъект и издателя Lab6 Root CA, срок действия до 2036 года и корректные критичные расширения. Полная конфигурация приведена в приложении А.")
    add_figure(document, SHOTS / "03-root-ca.png", "Рисунок 3. Создание и проверка Root CA")

    document.add_heading("2. Промежуточный центр сертификации", level=2)
    base.add_paragraph(document, "Промежуточный CA имеет собственный ключ RSA-3072 и подписан Root CA. Для него установлены CA:TRUE, pathlen:0 и те же права подписи сертификатов и CRL. Нулевой pathlen запрещает создавать ниже ещё один CA, поэтому серверные и клиентские сертификаты подписываются непосредственно Intermediate CA.")
    base.add_caption(document, "Листинг 2. Создание Intermediate CA")
    base.add_code_block(document, """cd ~/lab6
openssl genrsa -out ca/intermediate/private/intermediate.key 3072
chmod 600 ca/intermediate/private/intermediate.key
openssl req -new -key ca/intermediate/private/intermediate.key \\
  -config ca/intermediate/intermediate-openssl.cnf \\
  -subj '/C=RU/O=Lab6/CN=Lab6 Intermediate CA' -out ca/intermediate/intermediate.csr
openssl ca -config ca/root/root-openssl.cnf -extensions v3_intermediate_ca \\
  -days 1825 -batch -notext -md sha256 \\
  -in ca/intermediate/intermediate.csr -out ca/intermediate/intermediate.crt
openssl verify -CAfile ca/root/root.crt ca/intermediate/intermediate.crt""", font_size=8.2)
    base.add_paragraph(document, "Команда openssl verify возвращает OK: подпись Intermediate CA корректна и цепочка до Root CA строится. Конфигурация Intermediate CA приведена в приложении Б.")
    add_figure(document, SHOTS / "04-intermediate-ca.png", "Рисунок 4. Выпуск Intermediate CA и проверка подписи")

    document.add_heading("3. Серверный сертификат и цепочка", level=2)
    base.add_paragraph(document, "Серверный сертификат содержит Subject CN=server.lab6.local, Extended Key Usage serverAuth и SAN с DNS-именем server.lab6.local и IP-адресом 192.168.60.10. SAN обязателен для современных клиентов; Common Name сам по себе больше не используется как основной идентификатор.")
    base.add_caption(document, "Листинг 3. Выпуск серверного сертификата")
    base.add_code_block(document, """cd ~/lab6
openssl genrsa -out server.key 2048
chmod 600 server.key
openssl req -new -key server.key \\
  -config ca/intermediate/intermediate-openssl.cnf \\
  -subj '/C=RU/O=Lab6/CN=server.lab6.local' -out server.csr
openssl ca -config ca/intermediate/intermediate-openssl.cnf \\
  -extensions server_cert -days 825 -batch -notext -md sha256 \\
  -in server.csr -out server.crt
cat server.crt ca/intermediate/intermediate.crt > fullchain.crt
openssl x509 -in server.crt -noout -subject -issuer -dates -ext subjectAltName
openssl verify -CAfile ca/root/root.crt \\
  -untrusted ca/intermediate/intermediate.crt server.crt""", font_size=8.2)
    base.add_paragraph(document, "Файл fullchain.crt содержит листовой сертификат и Intermediate CA. Сервер передаёт оба сертификата, а клиент строит цепочку до заранее доверенного Root CA. Проверка openssl verify завершилась результатом server.crt: OK.")
    add_figure(document, SHOTS / "05-server-cert.png", "Рисунок 5. SAN серверного сертификата и успешная проверка цепочки")

    document.add_heading("4. Nginx HTTPS и доверие на клиенте", level=2)
    base.add_paragraph(document, "Nginx слушает 80 и 443. HTTP-запросы перенаправляются на HTTPS с кодом 301. Для TLS разрешены только TLS 1.2 и TLS 1.3; добавлен HSTS. В качестве сертификата указан fullchain.crt, что обеспечивает передачу промежуточного CA.")
    base.add_code_block(document, """server {
    listen 80;
    server_name server.lab6.local 192.168.60.10;
    return 301 https://$host$request_uri;
}

server {
    listen 443 ssl http2;
    server_name server.lab6.local 192.168.60.10;
    ssl_certificate     /home/g3m/lab6/fullchain.crt;
    ssl_certificate_key /home/g3m/lab6/server.key;
    ssl_protocols TLSv1.2 TLSv1.3;
    ssl_ciphers HIGH:!aNULL:!MD5;
    add_header Strict-Transport-Security "max-age=31536000" always;
    root /var/www/html;
    index index.html;
}""", font_size=8.0)
    base.add_paragraph(document, "На клиенте Root CA скопирован в /usr/local/share/ca-certificates/lab6-root-ca.crt и добавлен командой update-ca-certificates. Имя server.lab6.local сопоставлено с 192.168.60.10 через /etc/hosts. После этого curl проверяет сертификат штатно, без -k.")
    base.add_code_block(document, """sudo cp lab6-root.crt /usr/local/share/ca-certificates/lab6-root-ca.crt
sudo update-ca-certificates
echo '192.168.60.10 server.lab6.local' | sudo tee -a /etc/hosts
curl -sSI https://server.lab6.local/""", font_size=8.4)
    add_figure(document, SHOTS / "06-client-trust.png", "Рисунок 6. Добавление Root CA в доверенное хранилище клиента")
    add_figure(document, SHOTS / "07-https-working.png", "Рисунок 7. HTTPS работает без -k; издатель — Lab6 Intermediate CA")
    base.add_paragraph(document, "Проверка цепочки выполняется в таком порядке: клиент получает fullchain.crt, проверяет подпись server.crt ключом Intermediate CA, затем проверяет подпись Intermediate CA ключом Root CA, после чего сверяет SAN с именем server.lab6.local. Корневой сертификат уже находится в trust store, поэтому цепочка считается доверенной.")

    document.add_heading("Продвинутый уровень. mTLS, CRL и анализ TLS", level=1)
    document.add_heading("5. Взаимная аутентификация", level=2)
    base.add_paragraph(document, "Клиентский сертификат подписан Intermediate CA и содержит Extended Key Usage clientAuth и Key Usage digitalSignature. При mTLS сервер запрашивает клиентский сертификат и проверяет его цепочку и назначение.")
    base.add_code_block(document, """cd ~/lab6
openssl genrsa -out client.key 2048
chmod 600 client.key
openssl req -new -key client.key \\
  -subj '/C=RU/O=Lab6/CN=client.lab6.local' -out client.csr
openssl ca -config ca/intermediate/intermediate-openssl.cnf \\
  -extensions client_cert -days 365 -batch -notext -md sha256 \\
  -in client.csr -out client.crt
openssl verify -CAfile ca/root/root.crt \\
  -untrusted ca/intermediate/intermediate.crt client.crt""", font_size=8.2)
    add_figure(document, SHOTS / "08-client-cert.png", "Рисунок 8. Клиентский сертификат с Extended Key Usage clientAuth")
    base.add_paragraph(document, "В Nginx включены ssl_verify_client on, проверка глубины цепочки и список доверенных CA. Первоначальная попытка с одним Intermediate CA дала HTTP 400: OpenSSL строил цепочку до Root и не находил его в списке доверия. Проблема устранена объединением Intermediate CA и Root CA в client-ca-chain.crt.")
    base.add_code_block(document, """cd ~/lab6
cat ca/intermediate/intermediate.crt ca/root/root.crt > client-ca-chain.crt

# В Nginx:
ssl_client_certificate /home/g3m/lab6/client-ca-chain.crt;
ssl_verify_client on;
ssl_verify_depth 2;""", font_size=8.4)
    base.add_paragraph(document, "Результат проверки: запрос без клиентского сертификата возвращает 400, с валидным сертификатом — HTTP/2 200. Это подтверждает, что сервер аутентифицирует не только себя перед клиентом, но и клиента перед сервером.")
    add_figure(document, SHOTS / "09-mtls.png", "Рисунок 9. mTLS: отказ без сертификата и успешный доступ с сертификатом")

    document.add_heading("6. Отзыв сертификата через CRL", level=2)
    base.add_paragraph(document, "Для проверки отзыва выпущен отдельный сертификат revoked.lab6.local. После создания исходного CRL он успешно подключался к сайту. Затем сертификат отозван, CRL перегенерирован и Nginx перезагружен. Чтобы OpenSSL мог проверить все звенья цепочки, CRL Root CA и CRL Intermediate CA объединены в ca/crl-chain.pem.")
    base.add_code_block(document, """cd ~/lab6
openssl ca -config ca/intermediate/intermediate-openssl.cnf \\
  -gencrl -out ca/intermediate/crl.pem
openssl ca -config ca/root/root-openssl.cnf \\
  -gencrl -out ca/root/crl.pem
cat ca/root/crl.pem ca/intermediate/crl.pem > ca/crl-chain.pem

openssl ca -config ca/intermediate/intermediate-openssl.cnf \\
  -revoke revoked.crt
openssl ca -config ca/intermediate/intermediate-openssl.cnf \\
  -gencrl -out ca/intermediate/crl.pem
cat ca/root/crl.pem ca/intermediate/crl.pem > ca/crl-chain.pem

# В Nginx:
ssl_crl /home/g3m/lab6/ca/crl-chain.pem;""", font_size=8.1)
    add_figure(document, SHOTS / "10-crl-before.png", "Рисунок 10. Тестовый клиент до отзыва: HTTP 200 при подключённом CRL")
    base.add_paragraph(document, "После отзыва серийного номера 2002 основной клиент продолжает получать 200, а отозванный — 400. Утилита openssl verify с -crl_check возвращает ошибку 23 certificate revoked. Это показывает различие между «сертификат невалиден по подписи» и «сертификат математически валиден, но отозван».")
    add_figure(document, SHOTS / "11-crl-revoked.png", "Рисунок 11. CRL: основной клиент 200, отозванный клиент 400")

    document.add_heading("7. Анализ TLS-рукопожатия в Wireshark", level=2)
    base.add_paragraph(document, "Трафик захватывался на внутреннем интерфейсе enp0s9 Client-VM. Для TLS 1.2 curl принудительно ограничивался параметрами --tlsv1.2 --tls-max 1.2. Для TLS 1.3 использовался режим по умолчанию. Переменная SSLKEYLOGFILE сохраняла сессионные ключи, поэтому Wireshark отображал расшифрованные сообщения TLS 1.3.")
    base.add_code_block(document, """sudo timeout 6 tshark -i enp0s9 -f 'tcp port 443' \\
  -w /tmp/tls12.pcapng -q &
sleep 1
SSLKEYLOGFILE=~/tls12.keys curl --tlsv1.2 --tls-max 1.2 \\
  --cert ~/lab6-client.crt --key ~/lab6-client.key \\
  https://server.lab6.local/ -o /dev/null
wait

sudo timeout 6 tshark -i enp0s9 -f 'tcp port 443' \\
  -w /tmp/tls13.pcapng -q &
sleep 1
SSLKEYLOGFILE=~/tls13.keys curl --tlsv1.3 \\
  --cert ~/lab6-client.crt --key ~/lab6-client.key \\
  https://server.lab6.local/ -o /dev/null
wait""", font_size=8.0)
    add_figure(document, SHOTS / "12-capture-tls12.png", "Рисунок 12. Захват TLS 1.2 и экспорт сессионных ключей")
    add_figure(document, SHOTS / "13-capture-tls13.png", "Рисунок 13. Захват TLS 1.3 и экспорт сессионных ключей")

    base.add_paragraph(document, "В TLS 1.2 ClientHello содержит версию TLS 1.2, SNI server.lab6.local и 28 предложенных cipher suites. ServerHello выбирает TLS_ECDHE_RSA_WITH_AES_256_GCM_SHA384 (0xC030). Далее сервер передаёт Certificate, Server Key Exchange с параметрами ECDHE, Certificate Request для mTLS и Server Hello Done.")
    add_figure(document, SHOTS / "14a-wireshark-tls12-clienthello-annotated.png", "Рисунок 14. TLS 1.2 ClientHello: SNI и список cipher suites")
    add_figure(document, SHOTS / "15a-wireshark-tls12-serverhello-annotated.png", "Рисунок 15. TLS 1.2 ServerHello: выбран ECDHE-RSA-AES256-GCM-SHA384")
    base.add_paragraph(document, "Клиент отвечает своим Certificate, Client Key Exchange с ECDHE-параметрами, Certificate Verify и Finished. Затем обе стороны отправляют Change Cipher Spec, после чего весь прикладной обмен защищён. Одновременное наличие Certificate Request и клиентского Certificate подтверждает mTLS.")
    add_figure(document, SHOTS / "16a-wireshark-tls12-clientauth-annotated.png", "Рисунок 16. TLS 1.2 mTLS: клиентский сертификат, ECDHE и Finished")
    base.add_paragraph(document, "В TLS 1.3 после ClientHello и ServerHello сервер сразу отправляет Change Cipher Spec для совместимости, затем Encrypted Extensions, Certificate Request, Certificate, Certificate Verify и Finished. Расширение key_share содержит параметры ECDHE; выбранная cipher suite — TLS_AES_256_GCM_SHA384. Благодаря SSLKEYLOGFILE сообщения показаны как расшифрованные, а не только как Application Data.")
    add_figure(document, SHOTS / "17a-wireshark-tls13-serverhello-annotated.png", "Рисунок 17. TLS 1.3 ServerHello с key_share и расшифрованным рукопожатием")

    document.add_heading("8. Дополнительное сравнение TLS 1.2 и TLS 1.3", level=2)
    base.add_caption(document, "Таблица 2. Различия, наблюдаемые в перехваченном трафике")
    base.add_table(document, ["Признак", "TLS 1.2", "TLS 1.3"], [
        ["Выбор версии", "ClientHello и ServerHello содержат TLS 1.2", "Поддерживаемые версии в extension, выбрана TLS 1.3"],
        ["Обмен ключами", "Отдельное сообщение Server Key Exchange", "Параметры в extension key_share"],
        ["Сертификат сервера", "Открытым текстом после ServerHello", "В зашифрованной части handshake"],
        ["ChangeCipherSpec", "Реально переключает защиту", "Оставлен для совместимости"],
        ["Прикладной протокол", "HTTP/2 после Finished", "HTTP/2 после Finished, session tickets отдельно"],
    ], widths=[4.2, 6.0, 6.0], font_size=10)
    base.add_paragraph(document, "Дополнительно проверены два режима отказа: отсутствие клиентского сертификата и предъявление отозванного сертификата. Оба варианта дают HTTP 400, но причины разные — в первом случае клиент не проходит аутентификацию, во втором сертификат отклоняется по CRL.")

    document.add_heading("Контрольные вопросы", level=1)
    document.add_heading("1. Что такое цепочка сертификатов и зачем нужны промежуточные CA?", level=2)
    base.add_paragraph(document, "Цепочка сертификатов — последовательность X.509-сертификатов, в которой каждый следующий сертификат удостоверяет открытый ключ предыдущего. В работе цепочка имеет вид server.lab6.local → Lab6 Intermediate CA → Lab6 Root CA. Клиент проверяет подпись листового сертификата ключом Intermediate, подпись Intermediate — ключом Root, после чего доверяет цепочке, если Root уже находится в trust store. Проверяются также срок действия, Basic Constraints, Key Usage, EKU, SAN и CRL.")
    base.add_paragraph(document, "Промежуточные CA нужны для разделения доверия и снижения риска: корневой ключ хранится offline и почти не используется, а повседневная выдача сертификатов выполняется Intermediate CA. Компрометация промежуточного CA позволяет отозвать его сертификат и перевыпустить цепочку без замены корня доверия. Ограничения pathlen не позволяют промежуточному CA создать произвольную глубокую иерархию.")

    document.add_heading("2. Как протокол TLS защищает от атак MitM?", level=2)
    base.add_paragraph(document, "TLS аутентифицирует сервер его сертификатом и подписью в CertificateVerify, а при mTLS — также клиента. Клиент проверяет цепочку до доверенного Root CA и сверяет имя или SAN с адресом, к которому подключается. Поэтому подмена сервера без валидного сертификата обнаруживается. Эфемерный ECDHE создаёт общий секрет, из которого выводятся сессионные ключи; запись трафика не позволяет вычислить этот секрет. Finished и MAC/AEAD защищают целостность рукопожатия и прикладных данных.")
    base.add_paragraph(document, "TLS не защищает от MitM, если пользователь вручную игнорирует предупреждение, если в trust store добавлен вредоносный корень или если атакующий законно получил сертификат у доверенного CA. Поэтому важны проверка имени, запрет -k в production, защита закрытых ключей CA и мониторинг выпуска сертификатов.")

    document.add_heading("3. В чем заключается механизм отзыва сертификатов (CRL и OCSP)?", level=2)
    base.add_paragraph(document, "CRL — подписанный CA список серийных номеров отозванных сертификатов с датой публикации и nextUpdate. Клиент или сервер загружает CRL и проверяет, не находится ли в нём серийный номер предъявленного сертификата. В работе CRL Intermediate CA содержал серийный номер 2002, после чего отозванный клиент получил HTTP 400, а openssl verify — ошибку certificate revoked.")
    base.add_paragraph(document, "OCSP позволяет запросить статус конкретного сертификата у responder и получить ответ good, revoked или unknown; он оперативнее CRL и не требует загружать весь список, но создаёт сетевой запрос и риск утечки факта посещения. Современные браузеры всё чаще используют OCSP stapling, когда сервер сам прикладывает подписанный ответ OCSP к TLS-сессии. Практическая защита комбинирует короткие сроки жизни сертификатов, CRL/OCSP, мониторинг и безопасное хранение ключей.")

    document.add_heading("Выводы", level=1)
    base.add_paragraph(document, "Развёрнут двухуровневый PKI и HTTPS на Nginx. Root CA и Intermediate CA имеют корректные расширения, серверный сертификат содержит SAN, а клиент доверяет цепочке через системное хранилище; curl без -k и openssl verify подтвердили её.")
    base.add_paragraph(document, "Реализован mTLS: валидный клиент получает 200, без сертификата — 400. После отзыва серийного номера 2002 CRL блокирует клиента. Wireshark показал ClientHello, ServerHello, ECDHE, Certificate/Request и Finished в TLS 1.2, а также расшифрованное рукопожатие TLS 1.3 с key_share.")
    base.add_paragraph(document, "Практический вывод: TLS защищает канал только при проверке цепочки, имени, срока действия и отзыва; ключи CA должны храниться отдельно, а CRL/OCSP — входить в эксплуатационный процесс.")

    document.add_page_break()
    document.add_heading("Приложение А. Конфигурация Root CA", level=1)
    base.add_listing(document, BASE / "code" / "root-openssl.cnf", "Листинг А.1. root-openssl.cnf")

    document.add_page_break()
    document.add_heading("Приложение Б. Конфигурация Intermediate CA", level=1)
    base.add_listing(document, BASE / "code" / "intermediate-openssl.cnf", "Листинг Б.1. intermediate-openssl.cnf")

    document.add_page_break()
    document.add_heading("Приложение В. Итоговая конфигурация Nginx", level=1)
    base.add_listing(document, BASE / "code" / "nginx-mtls.conf", "Листинг В.1. HTTPS и mTLS с проверкой CRL")

    document.add_page_break()
    document.add_heading("Приложение Г. Проверка цепочки и статуса отзыва", level=1)
    base.add_listing(document, ASSETS / "chain_verification.txt", "Листинг Г.1. Параметры сертификатов и openssl verify")
    base.add_listing(document, ASSETS / "crl_info.txt", "Листинг Г.2. CRL и результат проверки отозванного сертификата")

    document.add_page_break()
    document.add_heading("Приложение Д. Разбор TLS-трафика", level=1)
    base.add_listing(document, ASSETS / "tls_handshake.txt", "Листинг Д.1. Пакеты TLS 1.2 и TLS 1.3 из tshark")

    document.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    build_report()
