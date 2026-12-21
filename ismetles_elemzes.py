"""
Ismétlődő fordulatok kimutatása nagy nyelvi modellek által generált mesékben.

Bemenet: UTF-8 szövegfájl (alapértelmezés: mesek.txt), amelyben minden mese
egy "### <Modell> <korosztály>" sorral kezdődik, alatta a mese szövege.

A szkript modellenként megvizsgálja, hogy egy-egy mese négyszavas
fordulatainak (4-gramjainak) hány százaléka fordul elő ugyanannak a modellnek
valamelyik másik meséjében is. Minél magasabb az arány, annál sablonosabb,
annál inkább ismétli önmagát a modell.

Futtatás:  python ismetles_elemzes.py mesek.txt
"""
import re
import sys
from collections import Counter

N = 4  # a vizsgált fordulat hossza szavakban


def mesek_beolvasasa(fajlnev):
    """A fájlból {"ChatGPT 2-6": "szöveg", ...} szótárat készít."""
    mesek = {}
    aktualis = None
    with open(fajlnev, encoding="utf-8") as f:
        for sor in f:
            sor = sor.strip()
            if sor.startswith("### "):
                aktualis = sor[4:]
                mesek[aktualis] = ""
            elif aktualis and sor:
                mesek[aktualis] += " " + sor
    return mesek


def szavak(szoveg):
    """Kisbetűs szavak listája; az írásjelek, számok és emojik kimaradnak."""
    return re.findall(r"[a-záéíóöőúüű]+", szoveg.lower())


def ngramok(szolista, n=N):
    """Az egymást követő n szóból álló fordulatok halmaza."""
    return {tuple(szolista[i:i + n]) for i in range(len(szolista) - n + 1)}


def main():
    fajlnev = sys.argv[1] if len(sys.argv) > 1 else "mesek.txt"
    mesek = mesek_beolvasasa(fajlnev)
    modellek = sorted({nev.split()[0] for nev in mesek}, key=list(m.split()[0] for m in mesek).index)

    print(f"{'Modell':<10}{'Szó/mese':>10}{'Átl. ismétlés':>15}{'Fordulat >=3 mesében':>22}")
    for modell in modellek:
        nevek = [nev for nev in mesek if nev.split()[0] == modell]
        fordulatok = {nev: ngramok(szavak(mesek[nev])) for nev in nevek}

        aranyok = {}
        for nev in nevek:
            tobbi = set().union(*(fordulatok[m] for m in nevek if m != nev))
            aranyok[nev] = len(fordulatok[nev] & tobbi) / len(fordulatok[nev]) * 100

        gyakorisag = Counter(f for nev in nevek for f in fordulatok[nev])
        legalabb3 = [" ".join(f) for f, db in gyakorisag.items() if db >= 3]
        atl_szo = sum(len(szavak(mesek[n])) for n in nevek) / len(nevek)
        atlag = sum(aranyok.values()) / len(aranyok)
        print(f"{modell:<10}{atl_szo:>10.0f}{atlag:>14.1f}%{len(legalabb3):>22}")
        for nev in nevek:
            print(f"    {nev:<18}{aranyok[nev]:>6.1f}%")

    # Páronkénti átfedés a ChatGPT meséi között (sor: melyik mese, oszlop: mihez mérve)
    nevek = [nev for nev in mesek if nev.startswith("ChatGPT")]
    if nevek:
        print("\nChatGPT – páronkénti átfedés (%):")
        f = {nev: ngramok(szavak(mesek[nev])) for nev in nevek}
        print(" " * 8 + "".join(f"{n.split()[1]:>8}" for n in nevek))
        for a in nevek:
            cellak = "".join(
                f"{'–':>8}" if a == b else f"{len(f[a] & f[b]) / len(f[a]) * 100:>8.1f}"
                for b in nevek)
            print(f"{a.split()[1]:<8}{cellak}")


if __name__ == "__main__":
    main()
