# szakdolgozat-kodok: forráskód-áttekintő

Az eredeti mappaszerkezet a [szakdolgozat-kodok-review.zip](./szakdolgozat-kodok-review.zip) csomagban található. A másolat nem tartalmazza a PDF-et vagy a bemeneti Excel-adatfájlt.

## README.md

```text
# Szakdolgozati kódok – Bückő Anita

A PPKE ITK „Mesterséges Intelligencia Alkalmazásai” szakirányú továbbképzés portfólió-alapú szakdolgozatához tartozó kódok.

| Mappa | Tárgy | Tartalom |
|---|---|---|
| `szkript-nyelvek/` | Szkript nyelvek | San Francisco-i rendőrségi eseményadatok elemzése Pythonban (Google Colab) |
| `web-technologiak/` | Web technológiák | Ágenses Word-űrlapkitöltő nyílt súlyú nyelvi modellel (Google Colab) |

A ResearchOS (egyéni téma) kódja külön tárolóban található.

Az API-kulcsok nincsenek a kódban: a notebook a Colab „Secrets” funkciójából olvassa őket (`GROQ_API_KEY`).
```

## szkript-nyelvek/README.md

```text
# Szkript nyelvek

- `hazi-feladat/hazi_feladat.py` – az 1. házi feladat lekérdezései.
- `adat/1_Végleges adatbázis_Bückő Anita_GPS.xlsx` – a projekt bemeneti adatállománya (17 867 rekord, 9 oszlop: a 7 adatoszlop és a körzetenként megadott szélesség/hosszúság). A koordinátaoszlopokban a hosszúság előjel nélkül szerepel (122,4…; San Franciscóban valójában nyugati, azaz negatív érték), ezt a térképes megjelenítésnél figyelembe kell venni.
- A projektfeladat notebookja nem része a tárolónak; a program lépéseit a szakdolgozat 3.2. alfejezete és a C. melléklet dokumentálja.

**Adatforrás:** DataSF, Map of Police Department Incident Reports: 2018 to Present
(https://data.sfgov.org/Public-Safety/Map-of-Police-Department-Incident-Reports-2018-to-/jq29-s5wp).
Az elemzett kivonat: 2025. évi események, 3 kategória, 6 körzet, 17 867 rekord, 7 oszlop (magyarosított fejlécekkel).
```

## szkript-nyelvek/hazi-feladat/hazi_feladat.py

```python
# Szkript nyelvek – 1. házi feladat: az adatbázis lekérdezései (Google Colab)
# Az adatfájl (1_Végleges adatbázis_Bückő Anita.xlsx) a San Francisco-i rendőrségi
# eseményadatok 2025. évi, magyarosított kivonata (lásd a README-t).
import pandas as pd

file_path = "1_Végleges adatbázis_Bückő Anita.xlsx"
df = pd.read_excel(file_path)
print(df.columns)

# 1. Szerdai napokon elkövetett lopások száma
szurt_df = df[
    (df['Esemény napja a héten'].str.lower() == 'szerda') &
    (df['Esemény kategóriája'].str.contains('Lopás', case=False, na=False))
]
print(f"Szerdai napokon elkövetett lopások száma: {len(szurt_df)}")

# 2. A Vízparti körzetben hétfői események száma
szurt_df = df[
    (df['Rendőrségi körzet'].str.lower() == 'vízparti') &
    (df['Esemény napja a héten'].str.lower() == 'hétfő')
]
print(f"A Vízparti körzetben hétfői események száma: {len(szurt_df)}")

# 3. Az eseménykategóriák és a hét napjai közötti összefüggés
df_sub = df[['Esemény kategóriája', 'Esemény napja a héten']].dropna()
df_encoded = pd.get_dummies(df_sub, columns=['Esemény kategóriája', 'Esemény napja a héten'])
print(df_encoded.corr())
```

## web-technologiak/README.md

```text
# Web technológiák – ágenses űrlapkitöltő

`agens_urlapkitolto.ipynb`: a notebook két minta-űrlapot (munkavállalói adatlap, beszállítói regisztrációs lap) és négy fiktív forrásdokumentumot hoz létre, majd háromlépéses nyelvimodell-lánccal (kitöltő, ellenőrző, jelöltkereső ágens) és determinisztikus ellenőrzésekkel kitölti az űrlapokat.

- Modell: `openai/gpt-oss-120b` (Groq, OpenAI-kompatibilis API)
- Futtatás: Google Colab; a `GROQ_API_KEY` kulcsot a Colab „Secrets” részében kell megadni.
- A notebook kimenetei a tárolóból el lettek távolítva.
```

## web-technologiak/agens_urlapkitolto.ipynb

```python
api_key=userdata.get("GROQ_API_KEY")

!pip install -q python-docx pypdf openai

import os
from google.colab import userdata
from openai import OpenAI

# --- Mappák ---
BASE = "/content/agens_urlap"
DIRS = {
    "urlapok":  f"{BASE}/urlapok",
    "forrasok": f"{BASE}/forrasok",
    "kimenet":  f"{BASE}/kimenet",
}
for d in DIRS.values():
    os.makedirs(d, exist_ok=True)

# --- LLM-kliens (Groq, OpenAI-kompatibilis) ---
client = OpenAI(
    api_key=userdata.get("GROQ_API_KEY"),
    base_url="https://api.groq.com/openai/v1",
)

modellek = sorted(m.id for m in client.models.list().data)
print("Elérhető modellek:")
for m in modellek:
    print("  -", m)

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ---------- Segédfüggvények ----------
def uj_doc():
    d = Document()
    st = d.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(11)
    return d

def cim(d, szoveg):
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(szoveg)
    r.bold = True
    r.font.size = Pt(16)
    r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)

def alcim(d, szoveg):
    p = d.add_paragraph()
    r = p.add_run(szoveg)
    r.bold = True
    r.font.size = Pt(12)
    r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)

def mezo(d, cimke, helyorzo="_" * 30, egy_runban=False):
    p = d.add_paragraph()
    if egy_runban:
        p.add_run(cimke + ": " + helyorzo)
    else:
        r1 = p.add_run(cimke + ": ")
        r1.bold = True
        p.add_run(helyorzo)

def ketoszlopos_tabla(d, cimkek):
    t = d.add_table(rows=len(cimkek), cols=2)
    t.style = "Table Grid"
    for i, c in enumerate(cimkek):
        r = t.cell(i, 0).paragraphs[0].add_run(c)
        r.bold = True
    return t

# ================= PÉLDA 1: Munkavállalói adatlap =================
d = uj_doc()
cim(d, "MUNKAVÁLLALÓI ADATLAP")
p = d.add_paragraph()
p.add_run("Kérjük, az adatlapot olvashatóan töltse ki!").italic = True

alcim(d, "1. Személyes adatok")
mezo(d, "Név")
mezo(d, "Születési hely, idő", "." * 40, egy_runban=True)
mezo(d, "Anyja neve")
mezo(d, "Lakcím")
mezo(d, "Telefonszám", "." * 25, egy_runban=True)
mezo(d, "E-mail cím")

alcim(d, "2. Munkaviszony adatai")
ketoszlopos_tabla(d, ["Munkakör", "Szervezeti egység", "Közvetlen vezető",
                      "Munkaviszony kezdete", "Heti munkaidő (óra)"])

alcim(d, "3. Egyéb")
mezo(d, "Gépjármű forgalmi rendszáma (céges parkoláshoz)")
d.add_paragraph()
mezo(d, "Kelt", "_" * 20)
mezo(d, "Munkavállaló aláírása", "_" * 25)
d.save(DIRS["urlapok"] + "/pelda1.docx")

# ================= PÉLDA 2: Beszállítói regisztrációs lap =================
d = uj_doc()
cim(d, "BESZÁLLÍTÓI REGISZTRÁCIÓS LAP")

alcim(d, "A) Cégadatok")
ketoszlopos_tabla(d, ["Cégnév", "Székhely", "Adószám", "Cégjegyzékszám",
                      "Alapítás éve", "Számlázási cím"])

alcim(d, "B) Kapcsolattartók")
t = d.add_table(rows=3, cols=3)
t.style = "Table Grid"
for j, fej in enumerate(["Szerep", "Név", "E-mail"]):
    t.cell(0, j).paragraphs[0].add_run(fej).bold = True
t.cell(1, 0).text = "Ügyvezető"
t.cell(2, 0).text = "Kapcsolattartó"

alcim(d, "C) Tevékenység")
mezo(d, "Fő tevékenységi kör")
mezo(d, "Éves árbevétel (előző üzleti év)", "." * 30, egy_runban=True)
mezo(d, "ISO

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ---------- Segédfüggvények ----------
def uj_doc():
    d = Document()
    st = d.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(11)
    return d

def cim(d, szoveg):
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(szoveg)
    r.bold = True
    r.font.size = Pt(16)
    r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)

def alcim(d, szoveg):
    p = d.add_paragraph()
    r = p.add_run(szoveg)
    r.bold = True
    r.font.size = Pt(12)
    r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)

def mezo(d, cimke, helyorzo="_" * 30, egy_runban=False):
    """Bekezdés típusú mező. egy_runban=True: címke és helyőrző egy run-ban (nehezebb eset)."""
    p = d.add_paragraph()
    if egy_runban:
        p.add_run(f"{cimke}: {helyorzo}")
    else:
        r1 = p.add_run(f"{cimke}: ")
        r1.bold = True
        p.add_run(helyorzo)

def ketoszlopos_tabla(d, cimkek):
    t = d.add_table(rows=len(cimkek), cols=2)
    t.style = "Table Grid"
    for i, c in enumerate(cimkek):
        r = t.cell(i, 0).paragraphs[0].add_run(c)
        r.bold = True
    return t

# ================= PÉLDA 1: Munkavállalói adatlap =================
d = uj_doc()
cim(d, "MUNKAVÁLLALÓI ADATLAP")
d.add_paragraph("Kérjük, az adatlapot nyomtatott betűkkel, olvashatóan töltse ki!").runs[0].italic = True

alcim(d, "1. Személyes adatok")
mezo(d, "Név")
mezo(d, "Születési hely, idő", "." * 40, egy_runban=True)
mezo(d, "Anyja neve")
mezo(d, "Lakcím")
mezo(d, "Telefonszám", "." * 25, egy_runban=True)
mezo(d, "E-mail cím")

alcim(d, "2. Munkaviszony adatai")
ketoszlopos_tabla(d, ["Munkakör", "Szervezeti egység", "Közvetlen vezető", "Munkaviszony kezdete", "Heti munkaidő (óra)"])

alcim(d, "3. Egyéb")
mezo(d, "Gépjármű forgalmi rendszáma (céges parkoláshoz)")
d.add_paragraph()
mezo(d, "Kelt", "_" * 20)
mezo(d, "Munkavállaló aláírása", "_" * 25)
d.save(f"{DIRS['urlapok']}/pelda1.docx")

# ================= PÉLDA 2: Beszállítói regisztrációs lap =================
d = uj_doc()
cim(d, "BESZÁLLÍTÓI REGISZTRÁCIÓS LAP")

alcim(d, "A) Cégadatok")
ketoszlopos_tabla(d, ["Cégnév", "Székhely", "Adószám", "Cégjegyzékszám", "Alapítás éve", "Számlázási cím"])

alcim(d, "B) Kapcsolattartók")
t = d.add_table(rows=3, cols=3)
t.style = "Table Grid"
for j, fej in enumerate(["Szerep", "Név", "E-mail"]):
    r = t.cell(0, j).paragraphs[0].add_run(fej)
    r.bold = True
t.cell(1, 0).text = "Ügyvezető"
t.cell(2, 0).text = "Kapcsolattartó"

alcim(d, "C) Tevékenység")
mezo(d, "Fő tevékenységi kör")
mezo(d, "Éves árbevétel (előző üzleti év)", "." * 30, egy_runban=True)
mezo(d, "ISO tanúsítványok")
d.add_paragraph()
mezo(d, "Dátum", "_" * 20)
mezo(d, "Cégszerű aláírás", "_" * 25)
d.save(f"{DIRS['urlapok']}/pelda2.docx")

# ================= FORRÁSDOKUMENTUMOK (fiktív adatok) =================
d = uj_doc()
cim(d, "Belépési jegyzőkönyv – HR")
d.add_paragraph(
    "A mai napon Kiss Eszter (született: Szeged, 1990. március 14.; anyja neve: Tóth

from docx import Document
import glob

def mutasd_szerkezetet(utvonal):
    doc = Document(utvonal)
    print(f"\n{'='*70}\n📄 {os.path.basename(utvonal)}\n{'='*70}")
    print("\n--- BEKEZDÉSEK ---")
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip():
            print(f"[P{i}] {p.text!r}")
    for t_i, table in enumerate(doc.tables):
        print(f"\n--- TÁBLÁZAT {t_i} ({len(table.rows)} sor) ---")
        for r_i, row in enumerate(table.rows):
            cellak = [c.text.strip() or "⬜" for c in row.cells]
            print(f"  [T{t_i} S{r_i}] " + " | ".join(cellak))

for f in sorted(glob.glob(f"{DIRS['urlapok']}/*.docx")):
    mutasd_szerkezetet(f)

print("\n📂 Forrásfájlok:")
for f in sorted(os.listdir(DIRS["forrasok"])):
    print("  -", f)

!pip install -q python-docx pypdf openai

import os, json, glob
from google.colab import userdata
from openai import OpenAI

BASE = "/content/agens_urlap"
DIRS = {
    "urlapok":  BASE + "/urlapok",
    "forrasok": BASE + "/forrasok",
    "kimenet":  BASE + "/kimenet",
}
for d in DIRS.values():
    os.makedirs(d, exist_ok=True)

client = OpenAI(
    api_key=userdata.get("GROQ_API_KEY"),
    base_url="https://api.groq.com/openai/v1",
)
MODEL = "openai/gpt-oss-120b"
print("OK – kapcsolat kész")

def llm_json(rendszer, felhasznalo):
    valasz = client.chat.completions.create(
        model=MODEL,
        messages=[
            {"role": "system", "content": rendszer},
            {"role": "user", "content": felhasznalo},
        ],
        temperature=0,
        response_format={"type": "json_object"},
    )
    return json.loads(valasz.choices[0].message.content)

print(llm_json(
    "Csak a megadott szövegből dolgozz. Ha egy adat nincs benne, legyen null. JSON-ban válaszolj.",
    'Szöveg: "Kovács Péter Budapesten lakik." Add vissza: {"nev":..., "varos":..., "szuletesi_datum":...}'
))

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

def uj_doc():
    d = Document()
    d.styles["Normal"].font.name = "Calibri"
    d.styles["Normal"].font.size = Pt(11)
    return d

def cim(d, szoveg):
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(szoveg)
    r.bold = True
    r.font.size = Pt(16)
    r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)

def alcim(d, szoveg):
    r = d.add_paragraph().add_run(szoveg)
    r.bold = True
    r.font.size = Pt(12)
    r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)

def mezo(d, cimke, helyorzo="_" * 30, egy_runban=False):
    p = d.add_paragraph()
    if egy_runban:
        p.add_run(cimke + ": " + helyorzo)
    else:
        p.add_run(cimke + ": ").bold = True
        p.add_run(helyorzo)

def ketoszlopos_tabla(d, cimkek):
    t = d.add_table(rows=len(cimkek), cols=2)
    t.style = "Table Grid"
    for i, c in enumerate(cimkek):
        t.cell(i, 0).paragraphs[0].add_run(c).bold = True

print("OK – segédfüggvények kész")


d = uj_doc()
cim(d, "MUNKAVÁLLALÓI ADATLAP")
d.add_paragraph().add_run("Kérjük, az adatlapot olvashatóan töltse ki!").italic = True

alcim(d, "1. Személyes adatok")
mezo(d, "Név")
mezo(d, "Születési hely, idő", "." * 40, egy_runban=True)
mezo(d, "Anyja neve")
mezo(d, "Lakcím")
mezo(d, "Telefonszám", "." * 25, egy_runban=True)
mezo(d, "E-mail cím")

alcim(d, "2. Munkaviszony adatai")
ketoszlopos_tabla(d, ["Munkakör", "Szervezeti egység", "Közvetlen vezető",
                      "Munkaviszony kezdete", "Heti munkaidő (óra)"])

alcim(d, "3. Egyéb")
mezo(d, "Gépjármű forgalmi rendszáma (céges parkoláshoz)")
d.add_paragraph()
mezo(d, "Kelt", "_" * 20)
mezo(d, "Munkavállaló aláírása", "_" * 25)

d.save(DIRS["urlapok"] + "/pelda1.docx")
print("OK – pelda1.docx elkészült")

d = uj_doc()
cim(d, "BESZÁLLÍTÓI REGISZTRÁCIÓS LAP")

alcim(d, "A) Cégadatok")
ketoszlopos_tabla(d, ["Cégnév", "Székhely", "Adószám", "Cégjegyzékszám",
                      "Alapítás éve", "Számlázási cím"])

alcim(d, "B) Kapcsolattartók")
t = d.add_table(rows=3, cols=3)
t.style = "Table Grid"
for j, fej in enumerate(["Szerep", "Név", "E-mail"]):
    t.cell(0, j).paragraphs[0].add_run(fej).bold = True
t.cell(1, 0).text = "Ügyvezető"
t.cell(2, 0).text = "Kapcsolattartó"

alcim(d, "C) Tevékenység")
mezo(d, "Fő tevékenységi kör")
mezo(d, "Éves árbevétel (előző üzleti év)", "." * 30, egy_runban=True)
mezo(d, "ISO tanúsítványok")
d.add_paragraph()
mezo(d, "Dátum", "_" * 20)
mezo(d, "Cégszerű aláírás", "_" * 25)

d.save(DIRS["urlapok"] + "/pelda2.docx")
print("OK – pelda2.docx elkészült")

HR_SZOVEG = """A mai napon Kiss Eszter (született: Szeged, 1990. március 14.; anyja neve: Tóth Mária) személyesen megjelent a HR osztályon. Állandó lakcíme: 6720 Szeged, Kárász utca 12. 2/5. Elérhetősége: kiss.eszter@pelda-mail.hu, mobil: +36 30 123 4567."""

SZERZODES_SZOVEG = """MUNKASZERZŐDÉS – KIVONAT
Munkavállaló: Kiss Eszter
Munkakör: környezetvédelmi szakértő
Szervezeti egység: Környezetvédelmi és Fenntarthatósági Osztály
Közvetlen vezető: Dr. Farkas Gábor osztályvezető
A munkaviszony kezdete: 2026. október 1.
Munkaidő: teljes munkaidő, heti 40 óra.
Céges mobiltelefon: +36 20 987 6543"""

CEG_SZOVEG = """Cégnév: Zöldfény Energetikai Kft. | Székhely: 1117 Budapest, Infopark sétány 3. | Adószám: 12345678-2-43 | Cégjegyzékszám: 01-09-123456 | Alapítás: 2011. | Ügyvezető: Szabó Krisztina. Fő tevékenység: napelemes rendszerek tervezése és kivitelezése (TEÁOR 4321)."""

EMAIL_SZOVEG = """Tárgy: Beszállítói regisztráció – Zöldfény Energetikai Kft.

Tisztelt Partnerünk!

Kapcsolattartóként Horváth Dániel beszerzési vezető (horvath.daniel@zoldfeny-pelda.hu) áll rendelkezésükre. Ügyvezetőnk, Szabó Krisztina e-mail címe: szabo.krisztina@zoldfeny-pelda.hu.
Cégünk ISO 9001 és ISO 14001 tanúsítással rendelkezik.
Számlázási címünk jelenleg megegyezik a székhellyel, de várhatóan a következő hónapban a 2040 Budaörs, Ipari park 7. címre változik.

Üdvözlettel: Horváth Dániel"""

d = uj_doc()
cim(d, "Belépési jegyzőkönyv – HR")
d.add_paragraph(HR_SZOVEG)
d.add_paragraph("Rögzítette: Nagy Bence HR-referens, 2026. szeptember 28.")
d.save(DIRS["forrasok"] + "/hr_belepesi_jegyzokonyv.docx")

d = uj_doc()
cim(d, "Cégkivonat (fiktív)")
d.add_paragraph(CEG_SZOVEG)
d.save(DIRS["forrasok"] + "/cegkivonat_zoldfeny.docx")

with open(DIRS["forrasok"] + "/munkaszerzodes_kivonat.txt", "w", encoding="utf-8") as f:
    f.write(SZERZODES_SZOVEG)
with open(DIRS["forrasok"] + "/email_kapcsolattarto.txt", "w", encoding="utf-8") as f:
    f.write(EMAIL_SZOVEG)

print("Űrlapok: ", sorted(os.listdir(DIRS["urlapok"])))
print("Források:", sorted(os.listdir(DIRS["forrasok"])))

def mutasd_szerkezetet(utvonal):
    doc = Document(utvonal)
    print("\n" + "=" * 60 + "\n" + os.path.basename(utvonal) + "\n" + "=" * 60)
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip():
            print(f"[P{i}] {p.text!r}")
    for t_i, table in enumerate(doc.tables):
        print(f"--- TÁBLÁZAT {t_i} ---")
        for r_i, row in enumerate(table.rows):
            print(f"  [T{t_i} S{r_i}] " + " | ".join(c.text.strip() or "⬜" for c in row.cells))

for f in sorted(glob.glob(DIRS["urlapok"] + "/*.docx")):
    mutasd_szerkezetet(f)


import re
from docx.table import Table
from docx.text.paragraph import Paragraph

# "Címke: ______" vagy "Címke: ......" vagy "Címke:" (üres)
MINTA = re.compile(r"^(?P<cimke>[^:]{2,80}):\s*(?P<hely>_{3,}|\.{3,}|…+)?\s*$")

def blokkok(doc):
    """Bekezdések és táblázatok a dokumentum valódi sorrendjében."""
    for el in doc.element.body.iterchildren():
        if el.tag.endswith("}p"):
            yield Paragraph(el, doc)
        elif el.tag.endswith("}tbl"):
            yield Table(el, doc)

def mezok_keresese(doc):
    mezok = []
    szakasz = ""
    p_i, t_i = -1, -1
    for b in blokkok(doc):
        # ---- Bekezdés ----
        if isinstance(b, Paragraph):
            p_i += 1
            szoveg = b.text.strip()
            if not szoveg:
                continue
            m = MINTA.match(szoveg)
            if m:
                mezok.append({
                    "id": f"M{len(mezok)+1}",
                    "cimke": m.group("cimke").strip(),
                    "szakasz": szakasz,
                    "tipus": "bekezdes",
                    "hely": {"p": p_i},
                    "helyorzo": m.group("hely") or "",
                })
            else:
                szakasz = szoveg          # nem mező -> szakaszcím / szöveg
        # ---- Táblázat ----
        else:
            t_i += 1
            sorok = b.rows
            fejlec = [c.text.strip() for c in sorok[0].cells]
            van_fejlec = len(sorok) > 1 and all(fejlec)
            for r_i, row in enumerate(sorok):
                if van_fejlec and r_i == 0:
                    continue
                latott = []                       # egyesített cellák kiszűrése
                for c_i, cell in enumerate(row.cells):
                    if any(cell._tc is x for x in latott):
                        continue
                    latott.append(cell._tc)
                    if cell.text.strip():
                        continue
                    sor_cimke = row.cells[0].text.strip() if c_i > 0 else ""
                    osz_cimke = fejlec[c_i] if van_fejlec else ""
                    cimke = " – ".join(x for x in [sor_cimke, osz_cimke] if x)
                    if not cimke:
                        continue
                    mezok.append({
                        "id": f"M{len(mezok)+1}",
                        "cimke": cimke,
                        "szakasz": szakasz,
                        "tipus": "cella",
                        "hely": {"t": t_i, "r": r_i, "c": c_i},
                        "helyorzo": "",
                    })
    return mezok

MEZOK = {}
for f in sorted(glob.glob(DIRS["urlapok"] + "/*.docx")):
    nev = os.path.basename(f)
    MEZOK[nev] = mezok_keresese(Document(f))
    print(f"\n📄 {nev} – {len(MEZOK[nev])} mező")
    for m in MEZOK[nev]:
        print(f"  {m['id']:>4} | {m['tipus']:8} | {m['szakasz'][:25]:25} | {m['cimke']}")

from pypdf import PdfReader

def docx_szoveg(utvonal):
    doc = Document(utvonal)
    reszek = [p.text for p in doc.paragraphs if p.text.strip()]
    for t in doc.tables:
        for row in t.rows:
            reszek.append(" | ".join(c.text.strip() for c in row.cells))
    return "\n".join(reszek)

def forras_beolvasas(utvonal):
    kit = os.path.splitext(utvonal)[1].lower()
    if kit == ".docx":
        return docx_szoveg(utvonal)
    if kit in (".txt", ".md", ".csv"):
        with open(utvonal, encoding="utf-8") as f:
            return f.read()
    if kit == ".pdf":
        return "\n".join(o.extract_text() or "" for o in PdfReader(utvonal).pages)
    return None   # nem támogatott formátum

FORRASOK = {}
for f in sorted(os.listdir(DIRS["forrasok"])):
    szoveg = forras_beolvasas(os.path.join(DIRS["forrasok"], f))
    if szoveg:
        FORRASOK[f] = szoveg
        print(f"✅ {f:35} {len(szoveg):5} karakter")
    else:
        print(f"⚠️ {f:35} kihagyva (nem támogatott vagy üres)")

RENDSZER = """Te egy űrlapkitöltő ágens vagy. Egy űrlap üres mezőit kell kitöltened KIZÁRÓLAG a megadott forrásdokumentumok alapján.

SZABÁLYOK:
1. Csak olyan adatot adj meg, amely szerepel a forrásokban. SOHA ne találj ki, ne következtess ki, ne egészíts ki adatot.
2. Ha egy mezőhöz nincs adat a forrásokban: "ertek": null, "statusz": "nem_talalt".
3. Minden kitöltött mezőhöz add meg:
   - "forras": a forrásfájl pontos neve,
   - "idezet": rövid, SZÓ SZERINTI részlet a forrásból, amely az adatot tartalmazza.
4. "statusz": "bizonytalan", ha:
   - több forrás eltérő értéket ad (pl. két különböző telefonszám),
   - az adat változhat vagy feltételes (pl. "várhatóan változik"),
   - nem egyértelmű, hogy az adat a mezőhöz tartozik-e.
   Ilyenkor add meg a legvalószínűbb értéket, és az "indoklas" mezőben írd le a problémát.
5. Aláírás, kelt, dátum (a kitöltés dátuma) és hasonló, kézzel kitöltendő mezők: "ertek": null, "statusz": "kezi", indoklással.
6. Az érték formája illeszkedjen a mezőhöz (pl. "Születési hely, idő" -> "Szeged, 1990. március 14.").
7. Ha minden rendben: "statusz": "kitoltve".

KIMENET – kizárólag ez a JSON:
{"mezok": [{"id": "...", "ertek": "..." vagy null, "forras": "..." vagy null, "idezet": "..." vagy null,
            "statusz": "kitoltve|bizonytalan|nem_talalt|kezi", "indoklas": "..."}]}
Minden kapott mező szerepeljen a válaszban, a saját id-jával."""

def norm(s):
    return re.sub(r"\s+", " ", (s or "")).strip().lower()

def mezok_kitoltese(mezok):
    forras_blokk = "\n\n".join(f"### FORRÁS: {nev}\n{szoveg}" for nev, szoveg in FORRASOK.items())
    mezo_lista = [{"id": m["id"], "cimke": m["cimke"], "szakasz": m["szakasz"]} for m in mezok]
    felh = ("ŰRLAPMEZŐK:\n" + json.dumps(mezo_lista, ensure_ascii=False, indent=1)
            + "\n\nFORRÁSDOKUMENTUMOK:\n" + forras_blokk)

    valasz = None
    for kiserlet in range(2):                     # egy újrapróbálkozás hiba esetén
        try:
            valasz = llm_json(RENDSZER, felh)
            break
        except Exception as e:
            print("⚠️ LLM-hiba, újrapróbálom:", e)
    talalt = {x.get("id"): x for x in (valasz or {}).get("mezok", [])}

    eredmeny = []
    for m in mezok:
        x = talalt.get(m["id"], {})
        e = {**m,
             "ertek":    x.get("ertek"),
             "forras":   x.get("forras"),
             "idezet":   x.get("idezet"),
             "statusz":  x.get("statusz", "nem_talalt"),
             "indoklas": x.get("indoklas", "")}
        # --- Ellenőrzés: van-e ilyen forrás, és benne van-e szó szerint az idézet? ---
        if e["ertek"] and e["statusz"] in ("kitoltve", "bizonytalan"):
            forras_szoveg = FORRASOK.get(e["forras"] or "", "")
            if not forras_szoveg:
                e["statusz"] = "bizonytalan"
                e["indoklas"] += " [Ellenőrzés: a megadott forrásfájl nem létezik.]"
            elif norm(e["idezet"]) not in norm(forras_szoveg):
                e["statusz"] = "bizonytalan"
                e["indoklas"] += " [Ellenőrzés: az idézet nem található szó szerint a forrásban.]"
        if not e["ertek"] and e["statusz"] in ("kitoltve", "bizonytalan"):
            e["statusz"] = "nem_talalt"
        eredmeny.append(e)
    return eredmeny

IKON = {"kitoltve": "✅", "bizonytalan": "⚠️", "nem_talalt": "❌", "kezi": "✍️"}

EREDMENYEK = {}
for nev, mezok in MEZOK.items():
    print(f"\n📄 {nev} – feldolgozás...")
    EREDMENYEK[nev] = mezok_kitoltese(mezok)
    for e in EREDMENYEK[nev]:
        print(f"  {IKON.get(e['statusz'], '?')} {e['cimke'][:35]:35} -> {e['ertek'] or '—'}")

ELLENORZO = """Te egy ellenőrző ágens vagy. Egy másik ágens kitöltött űrlapmezőket a forrásdokumentumok alapján.
A feladatod: minden mezőnél vizsgáld meg az ÖSSZES forrást, és döntsd el, hogy az érték BIZONYTALAN-e.

Bizonytalan, ha:
- bármely forrásban szerepel MÁS, a mezőhöz illő érték is (pl. másik telefonszám, másik cím, másik név),
- a forrás szerint az adat változik, változhat, ideiglenes vagy feltételes ("várhatóan", "jelenleg", "később"),
- az érték csak részben felel meg a mezőnek, vagy nem egyértelmű, hogy a mezőhöz tartozik.

Légy szigorú: ha kétséges, jelöld bizonytalannak. Emberi ellenőrzés jobb, mint egy hibás adat.

KIMENET – kizárólag ez a JSON:
{"ellenorzes": [{"id": "...", "bizonytalan": true/false, "indoklas": "rövid magyarázat, alternatív érték(ek) forrással"}]}"""

def ellenorzes(eredmeny):
    kitoltott = [{"id": e["id"], "mezo": e["cimke"], "ertek": e["ertek"], "forras": e["forras"]}
                 for e in eredmeny if e["statusz"] == "kitoltve"]
    if not kitoltott:
        return eredmeny
    forras_blokk = "\n\n".join(f"### FORRÁS: {nev}\n{szoveg}" for nev, szoveg in FORRASOK.items())
    felh = ("KITÖLTÖTT MEZŐK:\n" + json.dumps(kitoltott, ensure_ascii=False, indent=1)
            + "\n\nFORRÁSDOKUMENTUMOK:\n" + forras_blokk)
    try:
        v = llm_json(ELLENORZO, felh)
    except Exception as ex:
        print("⚠️ Ellenőrzési hiba:", ex)
        return eredmeny
    jelzesek = {x.get("id"): x for x in v.get("ellenorzes", [])}
    for e in eredmeny:
        j = jelzesek.get(e["id"])
        if e["statusz"] == "kitoltve" and j and j.get("bizonytalan"):
            e["statusz"] = "bizonytalan"
            e["indoklas"] = (e["indoklas"] + " [Ellenőrző ágens: " + j.get("indoklas", "") + "]").strip()
    return eredmeny

for nev in EREDMENYEK:
    print(f"\n📄 {nev} – ellenőrzés...")
    EREDMENYEK[nev] = ellenorzes(EREDMENYEK[nev])
    for e in EREDMENYEK[nev]:
        print(f"  {IKON.get(e['statusz'], '?')} {e['cimke'][:35]:35} -> {e['ertek'] or '—'}")
        if e["statusz"] == "bizonytalan":
            print(f"       ↳ {e['indoklas']}")

JELOLT = """Te egy adatkereso agens vagy. Minden megadott urlapmezohoz gyujtsd ki a forrasdokumentumokbol
az OSSZES olyan erteket, amely ugyanahhoz a szemelyhez vagy szervezethez tartozik, es esszeruen beirhato lenne a mezobe.

Fontos:
- Telefonszamnal: MINDEN telefonszam, amely a szemelyhez tartozik (magan, ceges, mobil, vezetekes).
- Cimnel: MINDEN cim, amely a mezohoz illhet, a jovobeli vagy tervezett cimeket is beleertve.
- Ne szurj, ne merlegelj: inkabb sorolj fel tobbet. A dontest nem te hozod meg.
- Mas szemely adatait ne sorold fel (pl. az ugyvezeto mezojehez ne a kapcsolattarto e-mail cimet).

KIMENET - kizarolag ez a JSON:
{"jeloltek": [{"id": "...", "ertekek": [{"ertek": "...", "forras": "fajlnev", "megjegyzes": "pl. ceges / jovobeli"}]}]}"""


def kulcs(s):
    return re.sub(r"[^0-9a-záéíóöőúüű]", "", (s or "").lower())


def eltero_jeloltek(lista, kitoltott):
    """Azok a jeloltek, amelyek NINCSENEK benne a kitoltott ertekben."""
    k_kitoltott = kulcs(kitoltott)
    eltero = []
    for x in lista:
        k = kulcs(x.get("ertek"))
        if not k:
            continue
        if k in k_kitoltott or k_kitoltott in k:
            continue
        eltero.append(x)
    return eltero


def utkozesvizsgalat(eredmeny):
    vizsgalt = []
    for e in eredmeny:
        if e["statusz"] == "kitoltve":
            vizsgalt.append({"id": e["id"], "mezo": e["cimke"],
                             "szakasz": e["szakasz"], "kitoltott_ertek": e["ertek"]})
    if not vizsgalt:
        return eredmeny

    forras_blokk = ""
    for nev, szoveg in FORRASOK.items():
        forras_blokk += "### FORRAS: " + nev + "\n" + szoveg + "\n\n"

    felh = ("MEZOK:\n" + json.dumps(vizsgalt, ensure_ascii=False, indent=1)
            + "\n\nFORRASDOKUMENTUMOK:\n" + forras_blokk)

    try:
        v = llm_json(JELOLT, felh)
    except Exception as ex:
        print("Jeloltkeresesi hiba:", ex)
        return eredmeny

    jeloltek = {}
    for x in v.get("jeloltek", []):
        jeloltek[x.get("id")] = x.get("ertekek", [])

    for e in eredmeny:
        if e["statusz"] != "kitoltve":
            continue
        eltero = eltero_jeloltek(jeloltek.get(e["id"], []), e["ertek"])
        if eltero:
            e["statusz"] = "bizonytalan"
            reszek = []
            for x in eltero:
                resz = str(x.get("ertek")) + " (" + str(x.get("forras", "?"))
                if x.get("megjegyzes"):
                    resz += ", " + str(x["megjegyzes"])
                resz += ")"
                reszek.append(resz)
            e["indoklas"] = (e["indoklas"] + " [Utkozes - mas lehetseges ertek(ek): "
                             + "; ".join(reszek) + "]").strip()
    return eredmeny


for nev in EREDMENYEK:

if "eltero_jeloltek" not in globals():
    raise RuntimeError("A javitott 13. cella nincs lefuttatva! Futtasd le, majd ezt ujra.")

EREDMENYEK = {}
for nev, mezok in MEZOK.items():
    print("")
    print(nev + " - teljes lanc...")
    eredmeny = mezok_kitoltese(mezok)     # 1. kitolto agens + idezet-ellenorzes
    eredmeny = ellenorzes(eredmeny)       # 2. ellenorzo agens
    eredmeny = utkozesvizsgalat(eredmeny) # 3. utkozesvizsgalat
    EREDMENYEK[nev] = eredmeny
    for e in eredmeny:
        ikon = IKON.get(e["statusz"], "?")
        ertek = e["ertek"] or "-"
        print("  " + ikon + " " + e["cimke"][:35].ljust(35) + " -> " + ertek)
        if e["statusz"] == "bizonytalan":
            print("       -> " + e["indoklas"])

import copy

def uj_run_formazassal(p, minta_run, szoveg):
    r = p.add_run(szoveg)
    if minta_run is not None and minta_run._r.rPr is not None:
        r._r.insert(0, copy.deepcopy(minta_run._r.rPr))
    r.bold = False
    return r


def bekezdes_kitoltes(p, helyorzo, ertek):
    # 1. eset: a helyorzo egy run-ban van -> csere a run-on belul
    if helyorzo:
        for run in p.runs:
            if helyorzo in run.text:
                run.text = run.text.replace(helyorzo, ertek, 1)
                return
        # 2. eset: a helyorzo tobb run-ra szakadt
        hely_runok = [r for r in p.runs if r.text and re.fullmatch(r"[_.\s]+", r.text)]
        if hely_runok:
            hely_runok[0].text = ertek
            for r in hely_runok[1:]:
                r.text = ""
            return
    # 3. eset: nincs helyorzo -> uj run a meglevo formazassal
    minta = p.runs[-1] if p.runs else None
    uj_run_formazassal(p, minta, " " + ertek)


def cella_kitoltes(doc, hely, ertek):
    tabla = doc.tables[hely["t"]]
    cell = tabla.cell(hely["r"], hely["c"])
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = ertek
        return
    minta = None
    for c in tabla.rows[hely["r"]].cells:
        if c.paragraphs and c.paragraphs[0].runs:
            minta = c.paragraphs[0].runs[0]
            break
    uj_run_formazassal(p, minta, ertek)


def kimeneti_ut(nev):
    alap = os.path.splitext(nev)[0]
    ut = os.path.join(DIRS["kimenet"], alap + "_kitoltve.docx")
    i = 2
    while os.path.exists(ut):
        ut = os.path.join(DIRS["kimenet"], alap + "_kitoltve_" + str(i) + ".docx")
        i += 1
    return ut

print("OK - beiro fuggvenyek betoltve")

BIZONYTALANT_IS_BEIR = True   # True: a bizonytalan mezok a legvaloszinubb ertekkel kerulnek be (es listazzuk oket)
                              # False: a bizonytalan mezok is uresen maradnak

KIMENETI_FAJLOK = {}
for nev, eredmeny in EREDMENYEK.items():
    eredeti = os.path.join(DIRS["urlapok"], nev)
    doc = Document(eredeti)
    beirt = 0
    for e in eredmeny:
        if not e["ertek"]:
            continue
        if e["statusz"] == "kitoltve" or (e["statusz"] == "bizonytalan" and BIZONYTALANT_IS_BEIR):
            if e["tipus"] == "bekezdes":
                bekezdes_kitoltes(doc.paragraphs[e["hely"]["p"]], e["helyorzo"], e["ertek"])
            else:
                cella_kitoltes(doc, e["hely"], e["ertek"])
            beirt += 1
    ut = kimeneti_ut(nev)
    if os.path.abspath(ut) == os.path.abspath(eredeti):
        raise RuntimeError("Vedelem: az eredeti fajl nem irhato felul!")
    doc.save(ut)
    KIMENETI_FAJLOK[nev] = ut
    print(nev + " -> " + os.path.basename(ut) + " (" + str(beirt) + " mezo beirva)")

for ut in KIMENETI_FAJLOK.values():
    mutasd_szerkezetet(ut)

def riport(nev, eredmeny, kimenet):
    sorok = []
    sorok.append("=" * 70)
    sorok.append("URLAP: " + nev + "   ->   KITOLTOTT FAJL: " + os.path.basename(kimenet))
    sorok.append("=" * 70)

    sorok.append("")
    sorok.append("1. KITOLTOTT MEZOK ES FORRASAIK")
    for e in eredmeny:
        if e["statusz"] in ("kitoltve", "bizonytalan") and e["ertek"]:
            jel = "  [ELLENORIZENDO]" if e["statusz"] == "bizonytalan" else ""
            sorok.append("- " + e["cimke"] + ": " + e["ertek"] + jel)
            sorok.append("    Forras: " + str(e["forras"]))
            sorok.append("    Idezet: \"" + str(e["idezet"]) + "\"")

    sorok.append("")
    sorok.append("2. NEM TALALT ADAT (uresen hagyva)")
    hianyzo = [e for e in eredmeny if e["statusz"] == "nem_talalt"]
    if hianyzo:
        for e in hianyzo:
            sorok.append("- " + e["cimke"] + " -> a forrasokban nincs ra adat")
    else:
        sorok.append("- nincs")

    sorok.append("")
    sorok.append("3. BIZONYTALAN MEZOK - EMBERI ELLENORZES SZUKSEGES")
    bizonytalan = [e for e in eredmeny if e["statusz"] == "bizonytalan"]
    if bizonytalan:
        for e in bizonytalan:
            sorok.append("- " + e["cimke"] + " (beirt ertek: " + str(e["ertek"]) + ")")
            sorok.append("    Ok: " + e["indoklas"])
    else:
        sorok.append("- nincs")

    sorok.append("")
    sorok.append("4. KEZZEL KITOLTENDO MEZOK (uresen hagyva)")
    kezi = [e for e in eredmeny if e["statusz"] == "kezi"]
    if kezi:
        for e in kezi:
            sorok.append("- " + e["cimke"])
    else:
        sorok.append("- nincs")

    sorok.append("")
    sorok.append("OSSZESITES: " + str(len(eredmeny)) + " mezo | "
                 + str(sum(e["statusz"] == "kitoltve" for e in eredmeny)) + " kitoltve | "
                 + str(len(bizonytalan)) + " bizonytalan | "
                 + str(len(hianyzo)) + " nem talalt | "
                 + str(len(kezi)) + " kezi")
    return "\n".join(sorok)


teljes_riport = ""
for nev, eredmeny in EREDMENYEK.items():
    teljes_riport += riport(nev, eredmeny, KIMENETI_FAJLOK[nev]) + "\n\n"

print(teljes_riport)

RIPORT_UT = os.path.join(DIRS["kimenet"], "kitoltesi_riport.txt")
with open(RIPORT_UT, "w", encoding="utf-8") as f:
    f.write(teljes_riport)
print("Riport mentve: " + RIPORT_UT)

from google.colab import files

for ut in KIMENETI_FAJLOK.values():
    files.download(ut)
files.download(RIPORT_UT)
```
