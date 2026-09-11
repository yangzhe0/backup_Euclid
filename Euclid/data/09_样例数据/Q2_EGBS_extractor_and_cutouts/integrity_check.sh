#!/bin/bash
FILE="checksums.sha256"

echo "--- Checking Integrity ---"

total=$(wc -l < "$FILE")
current=0
errors=0

draw_bar() {
    local width=40
    local percent=$(( current * 100 / total ))
    local filled=$(( width * current / total ))
    local empty=$(( width - filled ))

    printf "\r[%s%s] %3d%% (%d/%d)" \
        "$(printf '%0.s#' $(seq 1 $filled))" \
        "$(printf '%0.s.' $(seq 1 $empty))" \
        "$percent" "$current" "$total"
}

# Process file-by-file for true progress
while read -r hash file; do
    current=$((current + 1))

    # Verify this file
    if ! echo "$hash  $file" | sha256sum -c --quiet -; then
        echo
        echo "ERROR: Integrity mismatch → $file"
        errors=$((errors + 1))
    fi

    draw_bar
done < "$FILE"

echo

if [ "$errors" -eq 0 ]; then
    echo "SUCCESS: All files listed in $FILE are intact."
    integrity_status="pass"
else
    echo "ERROR: $errors file(s) FAILED integrity check!"
    integrity_status="fail"
fi

echo -e "\n--- Checking for Extra (Unlisted) Files ---"

expected=$(awk '{print substr($0, index($0, " ") + 2)}' "$FILE" | sed 's|^\./||' | sort)
actual=$(find . -type f ! -name "$FILE" | sed 's|^\./||' | sort)
extras=$(comm -13 <(echo "$expected") <(echo "$actual"))

if [ -z "$extras" ]; then
    echo "SUCCESS: No extra files found."
else
    echo "WARNING: Extra files detected:"
    echo "$extras"
fi

echo -e "\n--------------------------"
if [[ "$integrity_status" == "pass" && -z "$extras" ]]; then
    echo "OVERALL STATUS: PERFECT"
else
    echo "OVERALL STATUS: ISSUES FOUND"
fi
