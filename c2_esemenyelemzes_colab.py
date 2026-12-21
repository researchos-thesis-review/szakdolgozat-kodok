import pandas as pd
import matplotlib.pyplot as plt
from google.colab import files
from IPython.display import display
 
print("Töltsd fel az Excel-fájlt!")
uploaded = files.upload()
 
fajlnev = list(uploaded.keys())[0]
 
print("A feltöltött fájl neve:", fajlnev)
 
def adat_beolvasas(fajlnev):
    try:
        df = pd.read_excel(fajlnev)
        print("Az Excel-fájl sikeresen beolvasva.")
        return df
 
    except FileNotFoundError:
        print("Hiba: a megadott fájl nem található.")
 
    except Exception as e:
        print(f"Hiba történt a beolvasás során: {e}")
 
df = adat_beolvasas(fajlnev)
 
if df is not None:
    display(df.head())
    print("Sorok száma:", df.shape[0])
    print("Oszlopok száma:", df.shape[1])
    print("Hiányzó adatok:")
    display(df.isnull().sum())
 
# 2. LÉPÉS – Adatok előkészítése és új elemzési változók létrehozása
 
import pandas as pd
import numpy as np
from IPython.display import display
 
def adatok_elokeszitese(df):
    """
    Az adatbázis előkészítése további elemzéshez.
    A függvény:
    - ellenőrzi az oszlopokat,
    - dátummá alakítja az esemény dátumát,
    - kinyeri a hónapot,
    - kezeli az esemény időpontját,
    - létrehozza az óra és napszak változókat.
    """
 
    df = df.copy()
 
    print("Adatelőkészítés megkezdve...")
 
    # 1. Elvárt oszlopok ellenőrzése
    elvart_oszlopok = [
        "Esemény dátuma",
        "Esemény időpontja",
        "Esemény éve",
        "Esemény napja a héten",
        "Esemény kategóriája",
        "Megoldás",
        "Rendőrségi körzet"
    ]
 
    hianyzo_oszlopok = []
 
    for oszlop in elvart_oszlopok:
        if oszlop not in df.columns:
            hianyzo_oszlopok.append(oszlop)
 
    if len(hianyzo_oszlopok) == 0:
        print("Minden szükséges oszlop megtalálható az adatbázisban.")
    else:
        print("Figyelem! Az alábbi oszlopok hiányoznak:")
        print(hianyzo_oszlopok)
 
    # 2. Esemény dátumának átalakítása
    if "Esemény dátuma" in df.columns:
        df["Esemény dátuma"] = pd.to_datetime(df["Esemény dátuma"], errors="coerce")
 
        df["Hónap száma"] = df["Esemény dátuma"].dt.month
 
        honap_nevek = {
            1: "január",
            2: "február",
            3: "március",
            4: "április",
            5: "május",
            6: "június",
            7: "július",
            8: "augusztus",
            9: "szeptember",
            10: "október",
            11: "november",
            12: "december"
        }
 
        df["Hónap neve"] = df["Hónap száma"].map(honap_nevek)
 
    # 3. Esemény időpontjának kezelése
    if "Esemény időpontja" in df.columns:
 
        # Ha az időpont már időformátumban van, abból kinyerjük az órát
        try:
            df["Óra"] = pd.to_datetime(
                df["Esemény időpontja"].astype(str),
                errors="coerce"
            ).dt.hour
        except Exception as e:
            print("Az időpont átalakításánál hiba történt:")
            print(e)
            df["Óra"] = np.nan
 
    # 4. Napszak besorolása
    def napszak_besorolas(ora):
        if pd.isna(ora):
            return "Ismeretlen"
        elif 5 <= ora < 12:
            return "Reggel"
        elif 12 <= ora < 18:
            return "Délután"
        elif 18 <= ora < 22:
            return "Este"
        else:
            return "Éjszaka"
 
    if "Óra" in df.columns:
        df["Napszak"] = df["Óra"].apply(napszak_besorolas)
 
    # 5. Szöveges oszlopok egységesítése
    szoveges_oszlopok = [
        "Esemény napja a héten",
        "Esemény kategóriája",
        "Megoldás",
        "Rendőrségi körzet"
    ]
 
    for oszlop in szoveges_oszlopok:
        if oszlop in df.columns:
            df[oszlop] = df[oszlop].astype(str).str.strip()
 
    print("Adatelőkészítés befejezve.")
 
    return df
 
 
# Az előkészített adatbázis létrehozása
df_elokeszitett = adatok_elokeszitese(df)
 
print("\nAz előkészített adatbázis első 10 sora:")
display(df_elokeszitett.head(10))
 
print("\nAz előkészített adatbázis oszlopai:")
display(df_elokeszitett.columns.tolist())
 
print("\nAz újonnan létrehozott elemzési változók áttekintése:")
display(df_elokeszitett[[
    "Esemény dátuma",
    "Esemény időpontja",
    "Hónap száma",
    "Hónap neve",
    "Óra",
    "Napszak"
]].head(10))
 
# 3. LÉPÉS – Az interaktív szűréshez használható értékek ellenőrzése
 
print("Eseménykategóriák:")
display(sorted(df_elokeszitett["Esemény kategóriája"].unique()))
 
print("\nRendőrségi körzetek:")
display(sorted(df_elokeszitett["Rendőrségi körzet"].unique()))
 
print("\nMegoldási típusok:")
display(sorted(df_elokeszitett["Megoldás"].unique()))
 
print("\nNapszakok:")
display(sorted(df_elokeszitett["Napszak"].unique()))
 
print("\nÉvek:")
display(sorted(df_elokeszitett["Esemény éve"].unique()))
 
# 3/A. LÉPÉS – Interaktív szűrőfelület Google Colabban
# A beállításokat a cella bal oldalán / tetején megjelenő űrlapmezőkben lehet módosítani.
 
kategoria = "Rongálás" #@param ["Összes", "Lopás", "Rongálás", "Elveszett tárgyak"]
korzet = "Szolgáltatási negyed" #@param ["Összes", "Központ", "Vízparti", "Szolgáltatási negyed", "Angol", "Park"]
napszak = "Éjszaka" #@param ["Összes", "Reggel", "Délután", "Este", "Éjszaka", "Ismeretlen"]
megoldas = "Összes" #@param ["Összes", "nyitott/ nem lezárt", "letartóztatás/ idézés (felnőtt)"]
ev = 2025 #@param {type:"integer"}
 
# Az eredeti, előkészített adatbázisból indulunk ki
szurt_df = df_elokeszitett.copy()
 
# Év szerinti szűrés
if "Esemény éve" in szurt_df.columns:
    szurt_df = szurt_df[szurt_df["Esemény éve"] == ev]
 
# Kategória szerinti szűrés
if kategoria != "Összes":
    szurt_df = szurt_df[szurt_df["Esemény kategóriája"] == kategoria]
 
# Körzet szerinti szűrés
if korzet != "Összes":
    szurt_df = szurt_df[szurt_df["Rendőrségi körzet"] == korzet]
 
# Napszak szerinti szűrés
if napszak != "Összes":
    szurt_df = szurt_df[szurt_df["Napszak"] == napszak]
 
# Megoldási típus szerinti szűrés
if megoldas != "Összes":
    szurt_df = szurt_df[szurt_df["Megoldás"] == megoldas]
 
print("AKTUÁLIS SZŰRÉSI FELTÉTELEK")
print("-" * 40)
print(f"Év: {ev}")
print(f"Eseménykategória: {kategoria}")
print(f"Rendőrségi körzet: {korzet}")
print(f"Napszak: {napszak}")
print(f"Megoldás: {megoldas}")
 
print("\nSZŰRÉS EREDMÉNYE")
print("-" * 40)
print(f"A szűrés után megjelenített események száma: {len(szurt_df)}")
 
print("\nA szűrt adatállomány első 20 sora:")
display(szurt_df.head(20))
 
# 3/B. LÉPÉS – Gyors összesítés a szűrt adathalmazból
 
if len(szurt_df) == 0:
    print("A kiválasztott szűrési feltételekkel nincs megjeleníthető adat.")
else:
    print("Események megoszlása kategória szerint:")
    display(szurt_df["Esemény kategóriája"].value_counts())
 
    print("\nEsemények megoszlása rendőrségi körzet szerint:")
    display(szurt_df["Rendőrségi körzet"].value_counts())
 
    print("\nEsemények megoszlása napszak szerint:")
    display(szurt_df["Napszak"].value_counts())
 
    print("\nEsemények megoszlása megoldási típus szerint:")
    display(szurt_df["Megoldás"].value_counts())
 
# 4/A. LÉPÉS – Eseménykategóriák megjelenítése oszlopdiagramon
 
import matplotlib.pyplot as plt
 
if len(szurt_df) == 0:
    print("Nincs megjeleníthető adat a kiválasztott szűrési feltételek alapján.")
else:
    kategoria_gyakorisag = szurt_df["Esemény kategóriája"].value_counts()
 
    plt.figure(figsize=(10, 6))
    kategoria_gyakorisag.plot(kind="bar")
 
    plt.title("Események száma kategória szerint")
    plt.xlabel("Esemény kategóriája")
    plt.ylabel("Események száma")
    plt.xticks(rotation=45)
    plt.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    plt.show()
 
    print("Kategória szerinti darabszám:")
    display(kategoria_gyakorisag)
 
# 4/B. LÉPÉS – Események megjelenítése rendőrségi körzetenként
 
if len(szurt_df) == 0:
    print("Nincs megjeleníthető adat a kiválasztott szűrési feltételek alapján.")
else:
    korzet_gyakorisag = szurt_df["Rendőrségi körzet"].value_counts()
 
    plt.figure(figsize=(10, 6))
    korzet_gyakorisag.plot(kind="bar")
 
    plt.title("Események száma rendőrségi körzetenként")
    plt.xlabel("Rendőrségi körzet")
    plt.ylabel("Események száma")
    plt.xticks(rotation=45)
    plt.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    plt.show()
 
    print("Körzet szerinti darabszám:")
    display(korzet_gyakorisag)
 
# 4/C. LÉPÉS – Események megoszlása a hét napjai szerint
 
napok_sorrendje = ["hétfő", "kedd", "szerda", "csütörtök", "péntek", "szombat", "vasárnap"]
 
if len(szurt_df) == 0:
    print("Nincs megjeleníthető adat a kiválasztott szűrési feltételek alapján.")
else:
    nap_gyakorisag = szurt_df["Esemény napja a héten"].value_counts()
    nap_gyakorisag = nap_gyakorisag.reindex(napok_sorrendje).fillna(0)
 
    plt.figure(figsize=(10, 6))
    nap_gyakorisag.plot(kind="bar")
 
    plt.title("Események megoszlása a hét napjai szerint")
    plt.xlabel("A hét napja")
    plt.ylabel("Események száma")
    plt.xticks(rotation=45)
    plt.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    plt.show()
 
    print("Hét napjai szerinti darabszám:")
    display(nap_gyakorisag)
 
# 4/D. LÉPÉS – Események havi alakulása
 
if len(szurt_df) == 0:
    print("Nincs megjeleníthető adat a kiválasztott szűrési feltételek alapján.")
else:
    honap_sorrend = [
        "január", "február", "március", "április", "május", "június",
        "július", "augusztus", "szeptember", "október", "november", "december"
    ]
 
    havi_gyakorisag = szurt_df["Hónap neve"].value_counts()
    havi_gyakorisag = havi_gyakorisag.reindex(honap_sorrend).fillna(0)
 
    plt.figure(figsize=(12, 6))
    havi_gyakorisag.plot(kind="line", marker="o")
 
    plt.title("Események havi alakulása")
    plt.xlabel("Hónap")
    plt.ylabel("Események száma")
    plt.xticks(rotation=45)
    plt.grid(True, alpha=0.3)
    plt.tight_layout()
    plt.show()
 
    print("Havi darabszám:")
    display(havi_gyakorisag)
 
# 4/E. LÉPÉS – Események megoszlása napszak szerint
 
napszak_sorrend = ["Reggel", "Délután", "Este", "Éjszaka", "Ismeretlen"]
 
if len(szurt_df) == 0:
    print("Nincs megjeleníthető adat a kiválasztott szűrési feltételek alapján.")
else:
    napszak_gyakorisag = szurt_df["Napszak"].value_counts()
    napszak_gyakorisag = napszak_gyakorisag.reindex(napszak_sorrend).fillna(0)
 
    plt.figure(figsize=(8, 6))
    napszak_gyakorisag.plot(kind="bar")
 
    plt.title("Események megoszlása napszak szerint")
    plt.xlabel("Napszak")
    plt.ylabel("Események száma")
    plt.xticks(rotation=45)
    plt.grid(axis="y", alpha=0.3)
    plt.tight_layout()
    plt.show()
 
    print("Napszak szerinti darabszám:")
    display(napszak_gyakorisag)
 
# 4/F. LÉPÉS – Hőtérkép: hét napja és napszak kapcsolata
 
napok_sorrendje = ["hétfő", "kedd", "szerda", "csütörtök", "péntek", "szombat", "vasárnap"]
napszak_sorrend = ["Reggel", "Délután", "Este", "Éjszaka", "Ismeretlen"]
 
if len(szurt_df) == 0:
    print("Nincs megjeleníthető adat a kiválasztott szűrési feltételek alapján.")
else:
    hoterkep_adat = pd.crosstab(
        szurt_df["Esemény napja a héten"],
        szurt_df["Napszak"]
    )
 
    hoterkep_adat = hoterkep_adat.reindex(
        index=napok_sorrendje,
        columns=napszak_sorrend
    ).fillna(0)
 
    plt.figure(figsize=(10, 6))
    plt.imshow(hoterkep_adat, aspect="auto")
    plt.colorbar(label="Események száma")
 
    plt.xticks(range(len(hoterkep_adat.columns)), hoterkep_adat.columns, rotation=45)
    plt.yticks(range(len(hoterkep_adat.index)), hoterkep_adat.index)
 
    plt.title("Események hőtérképe a hét napja és napszak szerint")
    plt.xlabel("Napszak")
    plt.ylabel("A hét napja")
 
    for i in range(len(hoterkep_adat.index)):
        for j in range(len(hoterkep_adat.columns)):
            plt.text(j, i, int(hoterkep_adat.iloc[i, j]), ha="center", va="center")
 
    plt.tight_layout()
    plt.show()
 
    print("Hőtérkép alapadatai:")
    display(hoterkep_adat)
 
# 5/A. LÉPÉS – Összefoglaló mutatók előállítása a szűrt adatokból
 
if len(szurt_df) == 0:
    print("A kiválasztott szűrési feltételek alapján nincs értékelhető adat.")
else:
    osszes_esemeny = len(szurt_df)
 
    leggyakoribb_kategoria = szurt_df["Esemény kategóriája"].value_counts().idxmax()
    leggyakoribb_kategoria_db = szurt_df["Esemény kategóriája"].value_counts().max()
 
    leggyakoribb_korzet = szurt_df["Rendőrségi körzet"].value_counts().idxmax()
    leggyakoribb_korzet_db = szurt_df["Rendőrségi körzet"].value_counts().max()
 
    leggyakoribb_nap = szurt_df["Esemény napja a héten"].value_counts().idxmax()
    leggyakoribb_nap_db = szurt_df["Esemény napja a héten"].value_counts().max()
 
    leggyakoribb_napszak = szurt_df["Napszak"].value_counts().idxmax()
    leggyakoribb_napszak_db = szurt_df["Napszak"].value_counts().max()
 
    leggyakoribb_megoldas = szurt_df["Megoldás"].value_counts().idxmax()
    leggyakoribb_megoldas_db = szurt_df["Megoldás"].value_counts().max()
 
    print("ÖSSZEFOGLALÓ MUTATÓK")
    print("-" * 50)
    print(f"Vizsgált események száma: {osszes_esemeny}")
    print(f"Leggyakoribb eseménykategória: {leggyakoribb_kategoria} ({leggyakoribb_kategoria_db} eset)")
    print(f"Leginkább érintett rendőrségi körzet: {leggyakoribb_korzet} ({leggyakoribb_korzet_db} eset)")
    print(f"Leggyakoribb nap: {leggyakoribb_nap} ({leggyakoribb_nap_db} eset)")
    print(f"Leggyakoribb napszak: {leggyakoribb_napszak} ({leggyakoribb_napszak_db} eset)")
    print(f"Leggyakoribb megoldási típus: {leggyakoribb_megoldas} ({leggyakoribb_megoldas_db} eset)")
 
# 5/B. LÉPÉS – Százalékos arányok számítása
 
if len(szurt_df) == 0:
    print("A kiválasztott szűrési feltételek alapján nincs értékelhető adat.")
else:
    osszes_esemeny = len(szurt_df)
 
    kategoria_arany = round((leggyakoribb_kategoria_db / osszes_esemeny) * 100, 2)
    korzet_arany = round((leggyakoribb_korzet_db / osszes_esemeny) * 100, 2)
    nap_arany = round((leggyakoribb_nap_db / osszes_esemeny) * 100, 2)
    napszak_arany = round((leggyakoribb_napszak_db / osszes_esemeny) * 100, 2)
    megoldas_arany = round((leggyakoribb_megoldas_db / osszes_esemeny) * 100, 2)
 
    print("SZÁZALÉKOS ARÁNYOK")
    print("-" * 50)
    print(f"A leggyakoribb eseménykategória aránya: {kategoria_arany}%")
    print(f"A leginkább érintett körzet aránya: {korzet_arany}%")
    print(f"A leggyakoribb nap aránya: {nap_arany}%")
    print(f"A leggyakoribb napszak aránya: {napszak_arany}%")
    print(f"A leggyakoribb megoldási típus aránya: {megoldas_arany}%")
 
# 5/C. LÉPÉS – Automatikus szöveges értékelés generálása
 
if len(szurt_df) == 0:
    print("A kiválasztott szűrési feltételek alapján nem készült értékelés, mert nincs megjeleníthető adat.")
else:
    ertekeles = f"""
    Az aktuális szűrési feltételek alapján {osszes_esemeny} esemény került vizsgálatra.
    A leggyakoribb eseménykategória a(z) '{leggyakoribb_kategoria}', amely {leggyakoribb_kategoria_db} esetben fordult elő,
    ez az elemzett adathalmaz {kategoria_arany}%-át jelenti.
 
    A rendőrségi körzetek közül a(z) '{leggyakoribb_korzet}' körzet emelkedik ki,
    ahol {leggyakoribb_korzet_db} esemény szerepel az adatok között.
    Ez az összes vizsgált esemény {korzet_arany}%-át teszi ki.
 
    Az időbeli megoszlás alapján a legtöbb esemény a(z) '{leggyakoribb_nap}' napon történt,
    míg napszak szerint a(z) '{leggyakoribb_napszak}' időszak volt a legjellemzőbb.
    A leggyakoribb megoldási típus a(z) '{leggyakoribb_megoldas}' volt.
 
    Az eredmények alapján megállapítható, hogy az események nemcsak kategória szerint,
    hanem térbeli és időbeli szempontból is vizsgálhatók. Ez támogatja az adatvezérelt elemzést,
    és megalapozhatja a későbbi döntéstámogatási vagy prediktív elemzési megközelítéseket.
    """
 
    print(ertekeles)
 
# 5/D. LÉPÉS – Összefoglaló táblázat készítése
 
if len(szurt_df) == 0:
    print("A kiválasztott szűrési feltételek alapján nincs táblázatba rendezhető adat.")
else:
    osszefoglalo_tabla = pd.DataFrame({
        "Mutató": [
            "Vizsgált események száma",
            "Leggyakoribb eseménykategória",
            "Leginkább érintett rendőrségi körzet",
            "Leggyakoribb nap",
            "Leggyakoribb napszak",
            "Leggyakoribb megoldási típus"
        ],
        "Érték": [
            osszes_esemeny,
            leggyakoribb_kategoria,
            leggyakoribb_korzet,
            leggyakoribb_nap,
            leggyakoribb_napszak,
            leggyakoribb_megoldas
        ],
        "Darabszám": [
            osszes_esemeny,
            leggyakoribb_kategoria_db,
            leggyakoribb_korzet_db,
            leggyakoribb_nap_db,
            leggyakoribb_napszak_db,
            leggyakoribb_megoldas_db
        ],
        "Arány az összes vizsgált eseményhez képest (%)": [
            100,
            kategoria_arany,
            korzet_arany,
            nap_arany,
            napszak_arany,
            megoldas_arany
        ]
    })
