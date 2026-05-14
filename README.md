# xlsx2md — XLSX → Markdown konverter

Önálló kis Python program, ami egy Excel fájlt (`.xlsx`) **Markdown** táblázatokká
alakít. Egyetlen függősége az `openpyxl`.

Hasznos, ha:
- Egy táblázatot LLM-mel (ChatGPT, Claude, Gemini stb.) szeretnél feldolgoztatni —
  szöveges Markdown formában lényegesen pontosabban kezelik, mint a bináris XLSX-et.
- Wiki-be, README-be, GitHub Issue-ba akarsz beilleszteni egy táblázatot.
- Diffelhető, kereshető, verziókövethető formátumra van szükséged.

---

## Indítás — duplakattal (a leggyorsabb)

| Op.rendszer | Fájl | Hogyan |
|-------------|------|--------|
| **macOS** | `xlsx2md.command` | Dupla kattintás a Finderben. Interaktívan kéri az XLSX elérési útját (gépeld be, vagy húzd a terminál ablakba a Finderből — Mac automatikusan beszúrja az utat). |
| **Windows** | `xlsx2md.bat` | Dupla kattintás az Intézőben — interaktívan kéri a fájlt. **VAGY:** húzd rá a `.xlsx` fájlt a `xlsx2md.bat`-ra az Intézőben — automatikusan átadja a fájlt. |

A futtatás után megkérdezi:
1. **Kihagyandó oszlopok** — vesszővel elválasztva. ENTER, ha nem akarsz semmit kihagyni.
2. **Sheet-enként külön MD fájl?** — `I`/`N` (alapból `N` = egy közös MD fájl).

Az eredmény az XLSX **mellé** kerül `<eredeti_név>.md` néven (vagy `<eredeti_név>_<sheetname>.md` per-sheet módban).

---

## Indítás — parancssorból

```bash
# Alapeset: minden sheet egyetlen MD-be, az XLSX mellé
python3 xlsx2md.py input.xlsx

# Explicit kimeneti fájl
python3 xlsx2md.py input.xlsx --output /tmp/result.md

# Sheet-enként külön MD
python3 xlsx2md.py input.xlsx --per-sheet

# Egy vagy több oszlop kihagyása (a fejléc-cella szöveges egyezése alapján)
python3 xlsx2md.py input.xlsx --skip-columns "Megjegyzés" "Belső ID"

# Custom doc-cím (alapból az XLSX fájlnév)
python3 xlsx2md.py input.xlsx --name "Saját dokumentum-cím"

# Kombinálható
python3 xlsx2md.py data.xlsx --per-sheet --skip-columns "Belső ID" --name "Adatok"
```

---

## Mit csinál pontosan?

1. **Beolvassa** az XLSX-et az `openpyxl` könyvtárral (read-only, csak értékek — nem nyúl a fájlhoz).
2. **Minden munkalapot** Markdown táblázattá alakít:
   - Üres sorok kihagyva.
   - Üres cellák üres stringként.
   - A cellákban lévő `|` és sortörés escape-elve.
3. **Tartalomjegyzéket** generál (kombi módban) GitHub-stílusú anchor-okkal.
4. **Oszlop-kihagyás** (`--skip-columns`): csak a megadott _fejléc-szöveggel_ pontosan
   egyező oszlopokat ejti ki — az adatcellákban szereplő ugyanaz a szöveg érintetlen.

### Példa kimenet

```markdown
# Adatok

> Forrás: `data.xlsx` | 2 munkalap

## Tartalomjegyzék

1. [Termékek](#termékek)
2. [Beszállítók](#beszállítók)

---

## Termékek

| Termék | Ár | Kategória |
| --- | --- | --- |
| Toll | 250 | Iroda |
| Notebook | 850 | Iroda |
...
```

---

## CLI argumentumok

| Flag | Rövidítés | Leírás |
|------|-----------|--------|
| `input` | (poz.) | Kötelező — a bemeneti XLSX fájl elérési útja |
| `--output FILE` | `-o` | Kimeneti MD fájl. Alapból: `<input>.md` az XLSX mellé |
| `--per-sheet` | | Minden sheet külön MD fájlba: `<input>_<sheetname>.md` |
| `--skip-columns "A" "B"...` | | Header-egyezés alapján kihagyandó oszlopnevek |
| `--name CÍM` | | Egyedi doc-cím (alapból az XLSX fájlnév) |

---

## Telepítés

### 1. Python 3.8+ (előfeltétel)

Ellenőrizd először a parancssorból, hogy van-e Python:

```bash
python3 --version   # macOS / Linux
python --version    # Windows
```

Ha a parancs „command not found" / „nem futtatható programként ismert" jellegű hibát ad:

- **macOS**: a legegyszerűbb a [Homebrew](https://brew.sh) használata:
  ```bash
  brew install python
  ```
  Alternatíva: telepítő a [python.org/downloads](https://www.python.org/downloads/macos/) oldalról.

- **Windows**: töltsd le a telepítőt a [python.org/downloads](https://www.python.org/downloads/windows/) oldalról.
  **Fontos**: a telepítés első képernyőjén pipáld be a **„Add Python to PATH"** opciót,
  különben a `.bat` indító nem fogja megtalálni a `python` parancsot.

- **Linux** (Debian/Ubuntu):
  ```bash
  sudo apt update && sudo apt install python3 python3-pip
  ```

Ellenőrizd újra: `python3 --version` (vagy `python --version` Windows-on) — egy `Python 3.x.y` választ kell adjon.

### 2. openpyxl (Python csomag)

Az indítók (`xlsx2md.command` / `xlsx2md.bat`) **automatikusan** telepítik az
`openpyxl`-t, ha hiányzik. Ha kézzel szeretnéd:

```bash
pip3 install openpyxl     # macOS / Linux
pip install openpyxl       # Windows
```

---

## Gyakori esetek

### "Túl nagy lett a MD"

Egy XLSX → MD becsült méret: a teljes cellaszám × 2-5 szó. Ha túl nagy:

- **`--per-sheet`** — szétdarabolja sheet-enként, kisebb darabok lesznek.
- **`--skip-columns`** — egy óriási, kevéssé hasznos oszlop kivételével (pl. egy hosszú
  ID-katalógus oszlop) jelentősen csökkenthető a méret.

### "Egy oszlopban hosszú lista van, ami nem hasznos"

```bash
python3 xlsx2md.py data.xlsx --skip-columns "Belső azonosító"
```

A `--skip-columns` a fejléccella szövegét (`.strip()` után) hasonlítja össze egyezésre.
**Nem regex** — pontosan kell egyezzen.

### "A sheet-em neve speciális karaktert tartalmaz"

A `--per-sheet` mód a sheet nevét fájlnévhez konvertálja: alfanumerikus / `-_.` karaktereket
megőriz, mindent mást `_`-re cserél. Pl. `WF->Minta` → `WF-_Minta.md`.

### "Üres munkalapok"

Üres sheet-eknél a MD-ben `_(üres munkalap)_` szerepel — nem akad meg a generálás.

### "A drag-and-drop nem működik macOS-en"

Mac-en a `.command` fájlokra Finder-ből nem lehet húzni — Finder a `.command`-ot
duplakattra elindítja. **A Terminal.app ablakába** viszont tudsz fájlt húzni a path
kimásolásához. **Egyszerűbb**: indítsd a `.command`-ot duplakattal, és gépeld be (vagy
húzd a terminálba) az XLSX path-ot.

---

## Hibakezelés

| Hibaüzenet | Mit jelent |
|------------|-----------|
| `HIBA: az openpyxl csomag nincs telepítve` | Futtasd: `pip3 install openpyxl` |
| `HIBA: A bemeneti fájl nem létezik` | Ellenőrizd az XLSX elérési útját — szóköz, ékezet, idézőjelek |
| `openpyxl: a fájl nem nyitható meg` | Az XLSX sérült, jelszóval védett, vagy nem valódi XLSX (pl. `.xlsx`-ra átnevezett `.xls`) |
| `FIGYELEM: a fájl kiterjesztése nem .xlsx` | Próbálkozik, de a tartalomnak XLSX-nek kell lennie |

---

## Mit NEM csinál (jelenleg)

- Nem kezeli a **formulákat** szövegként — csak a kiszámolt értékeket olvassa
  (`data_only=True`).
- Nem őriz meg **képeket / diagramokat / cellaformázást** (szín, font stb.) — csak
  a táblázati adatokat.
- Nem támogatja az `.xls` (régi formátum), `.csv` és Google Sheets bemeneteket — csak
  `.xlsx`-et.

---

## Licenc

MIT
