#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")/.."

KEY128=$(cat artifacts/aes128.key)
KEY256=$(cat artifacts/aes256.key)
KEYCHACHA=$(cat artifacts/chacha20.key)
IV=$(cat artifacts/iv.hex)

if [ ! -f benchmark.dat ]; then
    head -c 16777216 /dev/urandom > benchmark.dat
fi

run_case() {
    local name=$1 cipher=$2 key=$3 mode=$4
    local -a key_args=(-K "$key")
    if [ "$mode" = "iv" ]; then
        key_args+=(-iv "$IV")
    fi

    /usr/bin/time -f "%e" -o "timing/${name}_enc.time" \
        openssl enc "-${cipher}" "${key_args[@]}" \
        -in benchmark.dat -out "artifacts/${name}.enc"
    /usr/bin/time -f "%e" -o "timing/${name}_dec.time" \
        openssl enc -d "-${cipher}" "${key_args[@]}" \
        -in "artifacts/${name}.enc" -out "artifacts/${name}.dec"
    cmp benchmark.dat "artifacts/${name}.dec"

    printf '%s\t%s\t%s\t%s\t%s\n' "$name" "$(cat "timing/${name}_enc.time")" \
        "$(cat "timing/${name}_dec.time")" "$(stat -c %s "artifacts/${name}.enc")" \
        "$(stat -c %s benchmark.dat)"
}

printf 'algorithm\tenc_time_s\tdec_time_s\tcipher_bytes\tplain_bytes\n' > artifacts/mode_benchmark.tsv
run_case aes128_ecb aes-128-ecb "$KEY128" noiv >> artifacts/mode_benchmark.tsv
run_case aes256_ecb aes-256-ecb "$KEY256" noiv >> artifacts/mode_benchmark.tsv
run_case aes128_cbc aes-128-cbc "$KEY128" iv >> artifacts/mode_benchmark.tsv
run_case aes256_cbc aes-256-cbc "$KEY256" iv >> artifacts/mode_benchmark.tsv
run_case chacha20 chacha20 "$KEYCHACHA" iv >> artifacts/mode_benchmark.tsv

column -t -s $'\t' artifacts/mode_benchmark.tsv
printf 'file benchmark.dat: %s bytes\n' "$(stat -c %s benchmark.dat)"
