#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")/.."

KEY128=$(cat artifacts/aes128.key)
KEY256=$(cat artifacts/aes256.key)
KEYCHACHA=$(cat artifacts/chacha20.key)
IV=$(cat artifacts/iv.hex)

run_case() {
    local name=$1
    local cipher=$2
    local key=$3

    /usr/bin/time -f "%e" -o "timing/${name}_enc.time" \
        openssl enc "-${cipher}" -K "$key" -iv "$IV" \
        -in test.txt -out "artifacts/${name}.enc"

    /usr/bin/time -f "%e" -o "timing/${name}_dec.time" \
        openssl enc -d "-${cipher}" -K "$key" -iv "$IV" \
        -in "artifacts/${name}.enc" -out "artifacts/${name}.dec"

    cmp test.txt "artifacts/${name}.dec"
    printf '%s\t%s\t%s\t%s\n' \
        "$name" \
        "$(cat "timing/${name}_enc.time")" \
        "$(cat "timing/${name}_dec.time")" \
        "$(stat -c %s "artifacts/${name}.enc")"
}

printf 'algorithm\tcipher\tenc_time_s\tdec_time_s\tsize_bytes\n' > artifacts/baseline_sizes.tsv
run_case aes128_cbc aes-128-cbc "$KEY128" >> artifacts/baseline_sizes.tsv
run_case aes256_cbc aes-256-cbc "$KEY256" >> artifacts/baseline_sizes.tsv
run_case chacha20 chacha20 "$KEYCHACHA" >> artifacts/baseline_sizes.tsv

cat artifacts/baseline_sizes.tsv
sha256sum artifacts/*.enc
