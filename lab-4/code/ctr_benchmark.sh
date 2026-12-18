#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")/.."

KEY=$(cat artifacts/aes256.key)
IV=$(cat artifacts/iv.hex)
head -c 8388608 benchmark.dat > ctr_input.bin

/usr/bin/time -f "%e" -o timing/openssl_ctr_enc.time \
    openssl enc -aes-256-ctr -K "$KEY" -iv "$IV" \
    -in ctr_input.bin -out artifacts/openssl_ctr.enc
/usr/bin/time -f "%e" -o timing/python_ctr_enc.time \
    python3 code/ctr_mode.py encrypt --key-file artifacts/aes256.key \
    --iv-file artifacts/iv.hex --input ctr_input.bin --output artifacts/python_ctr.enc

cmp artifacts/openssl_ctr.enc artifacts/python_ctr.enc
/usr/bin/time -f "%e" -o timing/openssl_ctr_dec.time \
    openssl enc -d -aes-256-ctr -K "$KEY" -iv "$IV" \
    -in artifacts/openssl_ctr.enc -out artifacts/openssl_ctr.dec
/usr/bin/time -f "%e" -o timing/python_ctr_dec.time \
    python3 code/ctr_mode.py decrypt --key-file artifacts/aes256.key \
    --iv-file artifacts/iv.hex --input artifacts/python_ctr.enc \
    --output artifacts/python_ctr.dec

cmp ctr_input.bin artifacts/openssl_ctr.dec
cmp ctr_input.bin artifacts/python_ctr.dec
cmp artifacts/openssl_ctr.enc artifacts/python_ctr.enc

printf 'method\tenc_time_s\tdec_time_s\tbytes\n' > artifacts/ctr_benchmark.tsv
printf 'OpenSSL AES-256-CTR\t%s\t%s\t%s\n' \
    "$(cat timing/openssl_ctr_enc.time)" "$(cat timing/openssl_ctr_dec.time)" \
    "$(stat -c %s artifacts/openssl_ctr.enc)" >> artifacts/ctr_benchmark.tsv
printf 'Python CTR (AES-ECB)\t%s\t%s\t%s\n' \
    "$(cat timing/python_ctr_enc.time)" "$(cat timing/python_ctr_dec.time)" \
    "$(stat -c %s artifacts/python_ctr.enc)" >> artifacts/ctr_benchmark.tsv

column -t -s $'\t' artifacts/ctr_benchmark.tsv
printf 'Byte-for-byte match: '
cmp -s artifacts/openssl_ctr.enc artifacts/python_ctr.enc && echo yes || echo no
sha256sum artifacts/openssl_ctr.enc artifacts/python_ctr.enc
