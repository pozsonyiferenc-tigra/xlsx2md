#!/bin/bash
cd "$(dirname "$0")"

echo "==================================="
echo "  XLSX → Markdown konverter"
echo "==================================="
echo ""

# Python ellenőrzés
if ! command -v python3 &> /dev/null; then
    echo "HIBA: Python 3 nincs telepítve!"
    read -p "Nyomj ENTER-t a bezáráshoz..."
    exit 1
fi

# openpyxl ellenőrzés
python3 -c "import openpyxl" 2>/dev/null || pip3 install openpyxl

# Path bekérés (vagy argv használat, ha drag-and-drop a Terminálba)
if [ -z "$1" ]; then
    echo "Húzd ide az XLSX fájlt a Finderből (vagy gépeld be az elérési útját),"
    echo "majd nyomj ENTER-t:"
    read INPUT
    # Idézőjelek + backslash-elt szóközök eltávolítása
    INPUT="${INPUT%\"}"
    INPUT="${INPUT#\"}"
    INPUT="${INPUT%\'}"
    INPUT="${INPUT#\'}"
    # A "drag & drop" Mac-en backslash-szel escape-eli a szóközöket — ezeket kibontjuk
    INPUT="${INPUT//\\ / }"
else
    INPUT="$1"
fi

if [ -z "$INPUT" ]; then
    echo "Nem adtál meg fájlt."
    read -p "Nyomj ENTER-t a bezáráshoz..."
    exit 1
fi

if [ ! -f "$INPUT" ]; then
    echo "HIBA: A fájl nem létezik: $INPUT"
    read -p "Nyomj ENTER-t a bezáráshoz..."
    exit 1
fi

# Kihagyandó oszlopok (opcionális)
echo ""
echo "Szeretnél oszlopot kihagyni? (pl. egy hosszú belső ID-listát)"
echo "Ha nem, csak nyomj ENTER-t. Több oszlop esetén vesszővel elválasztva."
read -p "Kihagyandó oszlop(ok): " SKIP_RAW

# Per-sheet?
echo ""
read -p "Sheet-enként külön MD fájl legyen? [i/N]: " PERSHEET
PERSHEET=${PERSHEET:-N}

# Parancsösszeállítás args tömbbel (idézés-biztos)
ARGS=(python3 xlsx2md.py "$INPUT")

if [ -n "$SKIP_RAW" ]; then
    ARGS+=("--skip-columns")
    # Vesszős listát tömbre bontunk
    IFS=',' read -ra SKIP_LIST <<< "$SKIP_RAW"
    for s in "${SKIP_LIST[@]}"; do
        # Vágjuk a vezető/követő szóközöket
        trimmed="$(echo "$s" | sed -e 's/^[[:space:]]*//' -e 's/[[:space:]]*$//')"
        if [ -n "$trimmed" ]; then
            ARGS+=("$trimmed")
        fi
    done
fi

if [[ "$PERSHEET" =~ ^[IiYy] ]]; then
    ARGS+=("--per-sheet")
fi

echo ""
echo "Futtatás..."
echo ""
"${ARGS[@]}"

echo ""
echo "==================================="
read -p "Nyomj ENTER-t a bezáráshoz..."
