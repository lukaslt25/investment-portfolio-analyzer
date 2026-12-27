# ==================================================
# 1. BIBLIOTEKOS
# ==================================================

import argparse
import shutil
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
import openpyxl
import csv
from datetime import datetime, timedelta
# Importuojame automatinį ECB valiutų kursų užkrovimą
from ecb_api import uzkrauti_ecb_kursus, apdoroti_ecb_duomenis

# ==================================================
# 2. FUNKCIJOS
# ==================================================

# Funkcija gauna sandorio datą ir ECB kursų žodyną
def rasti_ecb_kursa(data, ecb_kursai):

    # Pirmiausia ieškome kurso pagal sandorio datą
    ieskoma_data = data
    kursas = ecb_kursai.get(ieskoma_data.isoformat())
    bandymai = 0

    # Jei kurso nėra, ieškome iki 7 dienų atgal
    while kursas is None and bandymai < 7:
        ieskoma_data -= timedelta(days=1)
        kursas = ecb_kursai.get(ieskoma_data.isoformat())
        bandymai += 1

    # Grąžiname rastą kursą arba None
    return kursas

# Funkcija konvertuoja sandorio sumą į eurus
def konvertuoti_i_eur(suma, valiuta, data, ecb_kursai):

    if valiuta == "EUR":
        return suma
    elif valiuta == "USD":
        kursas = rasti_ecb_kursa(data, ecb_kursai)
        if kursas is not None:
            return suma/kursas
        else:
            raise ValueError(f"Nerastas ECB kursas: {data}")
    else:
        raise ValueError(f"Neatpažinta valiuta: {valiuta}")

# Funkcija suskaičiuoja perduoto sandorių sąrašo pirkimus ir pardavimus
def skaiciuoti_operacijas(sandoriai):

    # Sukuriame operacijų skaitiklius
    pirkimai = 0
    pardavimai = 0

    for sandoris in sandoriai:
        if sandoris[3] == "Pirkimas":
            pirkimai += 1
        elif sandoris[3] ==  "Pardavimas":
            pardavimai += 1

    # Grąžiname abu skaitiklius
    return pirkimai, pardavimai

# Funkcija apskaičiuoja likusių investicijų savikainą
def skaiciuoti_savikaina(sandoriai):

    # Sukuriame žodyną savikainai ir vienetams kaupti
    savikaina = {}

    # Apdorojame sandorius nuo seniausio iki naujausio
    for sandoris in sorted(sandoriai, key=lambda x: x[1].replace(tzinfo=None)):

        # Paimame reikalingus sandorio duomenis
        ticker = sandoris[2]
        operacija = sandoris[3]
        kiekis = float(sandoris[4])
        suma = float(sandoris[6])
        valiuta = sandoris[7]
        data = sandoris[1].date()
        komisiniai_eur = float(sandoris[8])

        if ticker not in savikaina:
            # Sukuriame pradinį instrumento įrašą
            savikaina[ticker] = {
                "kiekis": 0,
                "savikaina":0,
                "realizuotas_pl_eur":0
            }
        # Konvertuojame sandorio sumą į eurus
        suma_eur = konvertuoti_i_eur(suma, valiuta, data, ecb_kursai)

        if operacija == "Pirkimas":
            savikaina[ticker]["kiekis"] += kiekis
            savikaina[ticker]["savikaina"] +=  suma_eur + komisiniai_eur
        elif operacija == "Pardavimas":

            # Patikriname, ar parduodamas kiekis neviršija turimo likučio
            if kiekis > savikaina[ticker]["kiekis"] + 0.00000001:
                raise ValueError(f"Nepakanka {ticker} vienetų pardavimui")

            if savikaina[ticker]["kiekis"] > 0:
                vidutine_kaina = savikaina[ticker]["savikaina"]/ savikaina[ticker]["kiekis"]
                # Apskaičiuojame parduotų vienetų savikainą
                parduotu_vienetu_savikaina = vidutine_kaina * kiekis
                # Apskaičiuojame pardavimo realizuotą P/L
                realizuotas_pl_eur = suma_eur - parduotu_vienetu_savikaina - komisiniai_eur
                # Kaupiame realizuotą P/L ir mažiname pozicijos likutį bei savikainą
                savikaina[ticker]["realizuotas_pl_eur"] += realizuotas_pl_eur
                savikaina[ticker]["kiekis"] -= kiekis
                savikaina[ticker]["savikaina"] -= parduotu_vienetu_savikaina
            # Panaikiname skaičiavimo paklaidas visiškai uždarius poziciją
            if abs(savikaina[ticker]["kiekis"]) < 0.00000001:
                savikaina[ticker]["kiekis"] = 0
                savikaina[ticker]["savikaina"] = 0

    return savikaina

# Funkcija apskaičiuoja bendrą brokerio realizuotą P/L
def skaiciuoti_realizuota_pl(savikaina):
    realizuotas_pl = 0

    for duomenys in savikaina.values():
        realizuotas_pl += duomenys["realizuotas_pl_eur"]

    # Grąžiname sukauptą rezultatą
    return realizuotas_pl

# Funkcija apskaičiuoja istorines uždarytas pozicijas
def skaiciuoti_uzdarytas_pozicijas(sandoriai):

    # Kaupiame aktyvių pozicijų duomenis
    pozicijos = {}

    # Saugome visiškai uždarytų pozicijų istoriją
    uzdarytos_pozicijos = []

    for sandoris in sorted(sandoriai, key=lambda x: x[1].replace(tzinfo=None)):

        # Paimame reikalingus sandorio duomenis
        data = sandoris[1]
        ticker = sandoris[2]
        operacija = sandoris[3]
        kiekis = float(sandoris[4])
        suma = float(sandoris[6])
        valiuta = sandoris[7]
        komisiniai_eur = float(sandoris[8])
        if ticker not in pozicijos:
            pozicijos[ticker] = {
                "atidarymo_data": data,
                "kiekis": 0,
                "pirkimai_eur": 0,
                "pardavimai_eur": 0,
                "komisiniai_eur": 0
            }
        # Konvertuojame sandorio sumą į eurus
        suma_eur = konvertuoti_i_eur(suma, valiuta, data.date(), ecb_kursai)
        # Kaupiame pozicijos pirkimus
        if operacija == "Pirkimas":
            pozicijos[ticker]["kiekis"] += kiekis
            pozicijos[ticker]["pirkimai_eur"] += suma_eur
            pozicijos[ticker]["komisiniai_eur"] += komisiniai_eur
        # Kaupiame pozicijos pardavimus
        elif operacija == "Pardavimas":
            # Patikriname, ar pakanka vienetų pardavimui
            if kiekis > pozicijos[ticker]["kiekis"] + 0.00000001:
                raise ValueError(f"Nepakanka {ticker} vienetų pardavimui")
            pozicijos[ticker]["kiekis"] -= kiekis
            pozicijos[ticker]["pardavimai_eur"] += suma_eur
            pozicijos[ticker]["komisiniai_eur"] += komisiniai_eur
            # Patikriname, ar pozicija visiškai uždaryta
            if abs(pozicijos[ticker]["kiekis"]) < 0.00000001:
                realizuotas_pl_eur = pozicijos[ticker]["pardavimai_eur"] - pozicijos[ticker]["pirkimai_eur"] - pozicijos[ticker]["komisiniai_eur"]
                # Išsaugome visiškai uždarytos pozicijos istoriją
                uzdarytos_pozicijos.append({
                    "ticker": ticker,
                    "atidarymo_data": pozicijos[ticker]["atidarymo_data"],
                    "uzdarymo_data": data,
                    "pirkimai_eur": pozicijos[ticker]["pirkimai_eur"],
                    "pardavimai_eur": pozicijos[ticker]["pardavimai_eur"],
                    "komisiniai_eur": pozicijos[ticker]["komisiniai_eur"],
                    "realizuotas_pl_eur": realizuotas_pl_eur,
                })
                # Pašaliname uždarytą poziciją iš aktyvių pozicijų žodyno
                del pozicijos[ticker]

    return uzdarytos_pozicijos

# Funkcija spausdina suformatuotą skyriaus antraštę
def spausdinti_antraste(pavadinimas):
    print("\n" + "=" * 50)
    print(pavadinimas)
    print("=" * 50)

# Funkcija išveda brokerio uždarytų pozicijų istoriją
def spausdinti_uzdarytas_pozicijas(pavadinimas, uzdarytos_pozicijos):

    # Išvedame brokerio suvestinės antraštę
    spausdinti_antraste(pavadinimas)

    # Kaupiame bendrą uždarytų pozicijų rezultatą
    bendras_realizuotas_pl = 0

    # Išvedame lentelės stulpelių pavadinimus
    print(f"{'Ticker':<12}{'Atidaryta':<12}{'Uždaryta':<10}"
        f"{'Pirkimai':>12}{'Pardavimai':>12}"
        f"{'Komisiniai':>12}{'P/L EUR':>12}")

    # Pereiname per uždarytų pozicijų istoriją
    for pozicija in uzdarytos_pozicijos:
        ticker = pozicija["ticker"]
        atidarymo_data = pozicija["atidarymo_data"]
        uzdarymo_data = pozicija["uzdarymo_data"]
        pirkimai_eur = pozicija["pirkimai_eur"]
        pardavimai_eur = pozicija["pardavimai_eur"]
        komisiniai_eur = pozicija["komisiniai_eur"]
        realizuotas_pl_eur = pozicija["realizuotas_pl_eur"]
        bendras_realizuotas_pl += realizuotas_pl_eur
        # Išvedame uždarytos pozicijos duomenis
        print(f"{ticker:<12}{atidarymo_data:%Y-%m-%d}  "
            f"{uzdarymo_data:%Y-%m-%d}"
            f"{pirkimai_eur:>12.2f}{pardavimai_eur:>12.2f}"
            f"{komisiniai_eur:>12.2f}{realizuotas_pl_eur:>+12.2f}")
    print(f"{'Uždarytų pozicijų skaičius:':<30}{len(uzdarytos_pozicijos):>15}")
    print(f"{'Bendras realizuotas P/L:':<25}{bendras_realizuotas_pl:>20.2f} EUR")

# sukuriame funkcija t212 failmas atidaryti
def skaiciuoti_t212_kapitala(failo_pavadinimas):

    t212_inasai_eur = 0
    t212_isemimai_eur = 0
    t212_korteles_islaidos_eur = 0
    t212_grynieji_eur = 0
    t212_korteles_grazinimai_eur = 0
    t212_cashback_eur = 0
    t212_palukanos_eur = 0
    t212_korteles_mokestis_eur = 0
    
    
    # Atidarome Trading 212  csv failą
    with open(failo_pavadinimas, "r", encoding="utf-8-sig", newline="") as failas:
        skaitytuvas = csv.DictReader(failas)
    
        # Nuskaitome Trading 212 operacijų tipus ir sumas
        for eilute in skaitytuvas:
            operacija = eilute["Action"]
            suma = float(eilute["Total"])
            # Kaupiame Trading212 kapitalo įnašus ir išėmimus
            if operacija == "Deposit":
                t212_inasai_eur += suma
            elif operacija == "Withdrawal":
                t212_isemimai_eur += abs(suma)
            # Kaupiame kortelės išlaidas, grynųjų išėmimus ir mokėjimų grąžinimus
            elif operacija == "Card debit":
                t212_korteles_islaidos_eur += abs(suma)
            elif operacija == "Card ATM Withdrawal":
                t212_grynieji_eur += abs(suma)
            elif operacija == "Card credit":
                t212_korteles_grazinimai_eur += suma
            # Kaupiame cashback pajamas, palūkanas ir kortelės mokesčius
            elif operacija == "Spending cashback":
                t212_cashback_eur += suma
            elif operacija == "Interest on cash":
                t212_palukanos_eur += suma
            elif operacija == "New card cost":
                t212_korteles_mokestis_eur += abs(suma)


    return t212_inasai_eur, t212_isemimai_eur, t212_korteles_islaidos_eur, t212_grynieji_eur, t212_korteles_grazinimai_eur, t212_cashback_eur, t212_palukanos_eur, t212_korteles_mokestis_eur


# Atkuriame Freedom24 pinigų likučius originaliomis valiutomis
def skaiciuoti_f24_likucius(operaciju_lapas, sandoriai, keitimai):

    # Sukuriame žodyną valiutų likučiams kaupti
    likuciai = {"EUR": 0.0, "USD": 0.0}

        # Nuskaitome sąskaitos operacijų sumas ir valiutas
    for eilute in operaciju_lapas.iter_rows(min_row=2, values_only=True):
        suma = float(eilute[4])
        # Atnaujiname atitinkamos valiutos likutį
        valiuta = eilute[5]
        likuciai[valiuta] += suma
        # Įtraukiame prekybos sandorių pinigų srautus
    for sandoris in sandoriai:
        operacija = sandoris[3]
        suma = float(sandoris[6])
        valiuta = sandoris[7]
        if operacija == "Pirkimas":
            likuciai[valiuta] -= suma
        elif operacija == "Pardavimas":
            likuciai[valiuta] += suma
        # Įtraukiame valiutų keitimo operacijas
    for keitimas in keitimai:
        atiduota_valiuta, gauta_valiuta = keitimas["valiutu_pora"].split("/")
        atiduota_suma = keitimas["kiekis"]
        gauta_suma = keitimas["gauta_suma"]

        # Atnaujiname abiejų valiutų likučius
        likuciai[atiduota_valiuta] -= atiduota_suma
        likuciai[gauta_valiuta] += gauta_suma
        # Grąžiname apskaičiuotus valiutų likučius
    return likuciai
    
# ==================================================
# 3. ECB KURSŲ NUSKAITYMAS
# ==================================================

# Demonstraciją vykdome atskirame kataloge su išgalvotais duomenimis.
parser = argparse.ArgumentParser(description="Investicinio portfelio analizė")
parser.add_argument("--live", action="store_true", help="Naudoti darbo katalogo išrašus ir ECB API")
parser.add_argument("--f24-cash", type=float)
parser.add_argument("--t212-cash", type=float)
parser.add_argument("--zero-fee-usd", action="append", default=[], help="Patvirtinto F24 sandorio be komisinių USD numeris")
parser.add_argument("--demo-worker", action="store_true", help=argparse.SUPPRESS)
args = parser.parse_args()
if not args.live and not args.demo_worker:
    if args.f24_cash is not None or args.t212_cash is not None or args.zero_fee_usd:
        parser.error("Asmeniniams duomenims reikia --live")
    programa = Path(__file__).resolve()
    with TemporaryDirectory() as katalogas:
        for failas in (programa.parent / "sample_data").iterdir():
            if failas.suffix in (".xlsx", ".csv"):
                shutil.copyfile(failas, Path(katalogas) / failas.name)
        rezultatas = subprocess.run([sys.executable, "-B", str(programa), "--demo-worker"], cwd=katalogas)
    raise SystemExit(rezultatas.returncode)

if args.live:
    if args.f24_cash is None or args.t212_cash is None:
        parser.error("Nurodykite --f24-cash ir --t212-cash eurais")
    ecb_kursai = uzkrauti_ecb_kursus("2024-07-25")
else:
    print("DEMO | Sintetiniai duomenys ir fiksuotas kursas")
    ecb_kursai = apdoroti_ecb_duomenis(Path("ecb_kursai.csv").read_text(encoding="utf-8-sig"))

# ==================================================
# 4. FREEDOM24 SANDORIŲ APDOROJIMAS
# ==================================================

# Atidarome Freedom24 Excel failą skaitymui
darbo_knyga = openpyxl.load_workbook("f24_sandoriai.xlsx")

# Pasirenkame Freedom24 Excel lapą
lapas = darbo_knyga["sheet"]

valiutos_keitimai = 0

# Kaupiame Freedom24 investicinius sandorius
f24_sandoriai = []
# Kaupiame Freedom24 sandorių numerius
f24_numeriai = []
# Kaupiame Freedom24 valiutų keitimo operacijas
keitimu_irasai = []

# Saugome komisinius pagal sandorio numerį
komisiniai_pagal_numeri = {}

# Patvirtinti sandoriai be komisinių ir jų valiutos
f24_be_komisiniu_valiutos = dict.fromkeys(args.zero_fee_usd, "USD")

# Nuskaitome investicinius sandorius ir valiutos keitimus
for eilute in lapas.iter_rows(min_row=2, values_only=True):
    ticker = eilute[3]
    # Pašaliname nereikalingus tarpus iš operacijos pavadinimo
    operacija = eilute[4].strip()

    # Paimame sandorio vienetų kiekį iš Excel
    kiekis = eilute[5]

    # Paimame sandorio numerį iš pirmojo Excel stulpelio
    sandorio_numeris = eilute[0]

    # Paimame vieno instrumento kainą iš Freedom24 Excel
    kaina = float(eilute[6])

    # Paimame sandorio piniginę sumą
    suma = float(eilute[7])

    # Paimame sandorio datą iš Freedom24 Excel
    data = eilute[1]

    # Atskiriame valiutos keitimus nuo investicinių sandorių
    if ticker in ("USD/EUR", "EUR/USD"):
        valiutos_keitimai = valiutos_keitimai + 1
        # Apverčiame valiutų porą pirkimo operacijoms
        if operacija == "Pirkimas":
            valiutos = ticker.split("/")
            ticker = valiutos[1] + "/" + valiutos[0]
            kiekis, suma = suma, kiekis
            kaina = 1 / kaina

        # Išsaugome kiekvieną valiutos keitimą
        keitimu_irasai.append([data, ticker, kiekis, kaina, suma])

    # Apdorojame investicinius pirkimus ir pardavimus
    elif operacija in ("Pirkimas", "Pardavimas"):

        # Išsaugome investicinį sandorį bendru formatu
        f24_sandoriai.append(["Freedom24", data, ticker, operacija, kiekis, kaina, suma, None])
        f24_numeriai.append(sandorio_numeris)

# Sukuriame valiutų keitimo krypčių skaitiklius
keitimai_pagal_krypti = {
    "EUR/USD": 0,
    "USD/EUR": 0
}

# Suskaičiuojame kiekvienos krypties keitimus
for keitimas in keitimu_irasai:
    keitimai_pagal_krypti[keitimas[1]] += 1

# Sukuriame atskirą Freedom24 valiutų keitimų CSV failą
with open("f24_keitimai.csv", "w", encoding="utf-8-sig", newline="") as failas:
    rasytojas = csv.writer(failas)

    # Įrašome stulpelių pavadinimus
    rasytojas.writerow(["Data", "Valiutu pora", "Kiekis", "Kursas", "Suma", "Gauta valiuta"])
    # Įrašome visus sandorius į CSV
    for keitimas in keitimu_irasai:
        sandorio_valiuta = keitimas[1].split("/") [1]
        # Pridedame gautą valiutą prie CSV įrašo
        rasytojas.writerow(keitimas + [sandorio_valiuta])

# ==================================================
# 5. FREEDOM24 SĄSKAITOS OPERACIJOS
# ==================================================

operaciju_knyga = openpyxl.load_workbook("f24_operacijos.xlsx")

# Pasirenkame pirmą Excel lapą
operaciju_lapas = operaciju_knyga.active

# Sukuriame žodyną sandorių valiutoms kaupti
valiutos_pagal_numeri = {}

# Kaupiame komisinių sumas pagal valiutą
komisiniu_sumos = {
    "EUR": 0,
    "USD": 0,
}
dividendu_kiekis = 0
dividendu_sumos = {
    "EUR": 0,
    "USD": 0
}

f24_inasai_eur = 0
f24_isemimai_eur = 0

# Kaupiame USD pinigų srautą pagal istorinius ECB kursus
f24_usd_srautas_eur = 0

dividendu_mokesciai = 0
# Kaupiame istorines dividendų ir mokesčių vertes eurais
bruto_dividendai_eur = 0
dividendu_mokesciai_eur = 0
# Kaupiame kitus brokerio mokesčius eurais
kiti_mokesciai_eur = 0

# Nuskaitome visas sąskaitos operacijas

for eilute in operaciju_lapas.iter_rows(min_row=2, values_only=True):
    operacija = eilute[2].strip()
    suma = eilute[4]
    valiuta = eilute[5]
    komentaras = eilute[3]

    # Paimame kalendorinę sąskaitos operacijos datą
    data = eilute[1].date()
    if valiuta == "USD":
        usd_suma_eur = konvertuoti_i_eur(float(suma), valiuta, data, ecb_kursai)
        f24_usd_srautas_eur += usd_suma_eur
    
    # Kaupiame Freedom24 kapitalo įnašus ir išėmimus
    if operacija in ("Banko pervedimas", "Mokėjimas kortele"):
        kapitalo_srautas_eur = konvertuoti_i_eur(
            float(suma), valiuta, data, ecb_kursai
        )

        if kapitalo_srautas_eur > 0:
            f24_inasai_eur += kapitalo_srautas_eur
        elif kapitalo_srautas_eur < 0:
            f24_isemimai_eur += abs(kapitalo_srautas_eur)

    # Tikriname tik prekybos sandorių komisinius
    if operacija == "Komisiniai už sandorius":

        # Kaupiame komisinių sumas originaliomis valiutomis
        komisiniu_sumos[valiuta] += abs(float(suma))

        # Patikriname, ar komentare nurodyta prekybos valiuta
        if "trade currency: " in komentaras:

            # Ištraukiame sandorio numerį
            dalys = komentaras.split()
            sandorio_numeris = dalys[1]

            # Ištraukiame sandorio valiutą
            valiutos_dalys = komentaras.split("trade currency: ")
            sandorio_valiuta = valiutos_dalys[1].split(".")[0]

            # Išsaugome valiutą pagal sandorio numerį
            valiutos_pagal_numeri[sandorio_numeris] = sandorio_valiuta

            # Sukuriame sąrašą, jei sandorio numerio dar nėra žodyne
            if sandorio_numeris not in komisiniai_pagal_numeri:
                komisiniai_pagal_numeri[sandorio_numeris] = []

            # Išsaugome komisinio dydį ir jo valiutą
            komisiniai_pagal_numeri[sandorio_numeris].append([abs(float(suma)), valiuta])

        # Jei prekybos komisinio komentaras kitokio formato
        else:
            print("Netipinis prekybos komisinis:", repr(komentaras))

    # Kaupiame dividendus originalia valiuta ir eurais
    if operacija == "Dividendai":
        dividendu_kiekis += 1
        dividendu_sumos[valiuta] += float(suma)

        try:
            bruto_dividendai_eur += konvertuoti_i_eur(float(suma), valiuta, data, ecb_kursai)
        except ValueError:
            print("Nerastas dividendų ECB kursas:", data)

    # Kaupiame dividendų mokesčius
    if operacija == "Mokesčiai":
        dividendu_mokesciai += float(suma)

        try:
            dividendu_mokesciai_eur += konvertuoti_i_eur(float(suma), valiuta, data, ecb_kursai)
        except ValueError:
            print("Nerastas dividendų mokesčių ECB kursas:", data)

    if operacija == "Kiti mokesčiai":
        kiti_mokesciai_eur += abs(float(suma))

#Apskaičiuojame grynąjį įneštą kapitalą Freedom24 platformoje.
f24_grynasis_kapitalas_eur = f24_inasai_eur - f24_isemimai_eur

# Apskaičiuojame dividendus po išskaičiuotų mokesčių
neto_dividendai = dividendu_sumos["USD"] + dividendu_mokesciai

# Apskaičiuojame dividendų vertę eurais po mokesčių
neto_dividendai_eur = bruto_dividendai_eur + dividendu_mokesciai_eur

# Surenkame unikalius Freedom24 sandorių numerius
sandoriu_numeriai = set(str(n) for n in f24_numeriai)

# Surenkame numerius, kuriems radome komisinius
komisiniu_numeriai = set(komisiniai_pagal_numeri.keys())

# Randame sandorius be susietų komisinių
be_komisiniu = sandoriu_numeriai - komisiniu_numeriai

# Randame komisinius be atitinkamo sandorio
be_sandoriu = komisiniu_numeriai - sandoriu_numeriai

# Atmetame patvirtintus sandorius be komisinių
be_komisiniu = be_komisiniu - set(f24_be_komisiniu_valiutos)

# Įspėjame tik aptikę neatitikimų
if be_komisiniu:
    print("Sandoriai be komisinių:", be_komisiniu)

if be_sandoriu:
    print("Komisiniai be sandorių:", be_sandoriu)

# ==================================================
# 6. TRADING 212 SANDORIŲ NUSKAITYMAS
# ==================================================

# Sukuriame tuščią sąrašą Trading 212 sandoriams kaupti
t212_sandoriai = []

# Atidarome Trading 212 sandorių istoriją
with open("t212_operacijos.csv", "r", encoding="utf-8-sig", newline="") as failas:
    skaitytuvas = csv.DictReader(failas)

    # Nuskaitome visus Trading 212 sandorius
    for eilute in skaitytuvas:
        operacija = eilute["Action"]
        # Praleidžiame operacijas, kurios nėra prekybos sandoriai
        if operacija not in  ("Market buy", "Market sell"):
            continue

        ticker = eilute["Ticker"]
        kiekis = float(eilute["No. of shares"])
        # Paimame vieno ETF vieneto kainą iš Trading 212 CSV
        kaina = float(eilute["Price / share"])
        # Paimame bendrą sandorio sumą iš Trading 212 CSV
        suma = float(eilute["Total"])
        # Paimame valiutą, kuria pateikta sandorio suma
        valiuta = eilute["Currency (Total)"]

        # Paverčiame Trading 212 datos tekstą į datetime objektą
        data = datetime.fromisoformat(eilute["Time (UTC)"])

        # Suvienodiname operacijų pavadinimus
        if operacija == "Market buy":
            tipas = "Pirkimas"
            t212_sandoriai.append(["Trading212", data, ticker, tipas, kiekis, kaina, suma, valiuta])
        elif operacija == "Market sell":
            tipas = "Pardavimas"
            t212_sandoriai.append(["Trading212", data, ticker, tipas, kiekis, kaina, suma, valiuta])

# ==================================================
# 7. SANDORIŲ SUJUNGIMAS IR NORMALIZAVIMAS
# ==================================================

# Priskiriame rastas valiutas Freedom24 sandoriams
for i in range(len(f24_numeriai)):
    numeris = str(f24_numeriai[i])

    if numeris in valiutos_pagal_numeri:
        f24_sandoriai[i][7] = valiutos_pagal_numeri[numeris]
    elif numeris in f24_be_komisiniu_valiutos:
        f24_sandoriai[i][7] = f24_be_komisiniu_valiutos[numeris]

# Kaupiame Freedom24 prekybos sandorių USD srautą eurais
for sandoris in f24_sandoriai:
    if sandoris[7] == "USD":
        usd_suma_eur = konvertuoti_i_eur(
            sandoris[6], sandoris[7], sandoris[1].date(), ecb_kursai
        )

        if sandoris[3] == "Pirkimas":
            f24_usd_srautas_eur -= usd_suma_eur
        elif sandoris[3] == "Pardavimas":
            f24_usd_srautas_eur += usd_suma_eur

# Sujungiame abiejų brokerių sandorius
visi_sandoriai = f24_sandoriai + t212_sandoriai

# Rikiuojame sandorius pagal datą ir laiką
surikiuoti_sandoriai = sorted(
    visi_sandoriai,
    key=lambda sandoris: sandoris[1].replace(tzinfo=None)
)
# Tikriname, ar visi sujungti sandoriai turi 8 laukus
neteisingu_irasu = 0

for sandoris in visi_sandoriai:
    if len(sandoris) != 8:
        neteisingu_irasu = neteisingu_irasu + 1

# Įspėjame apie netinkamos struktūros sandorius
if neteisingu_irasu > 0:
    print("Neteisingų įrašų:", neteisingu_irasu)

# Skaičiuojame sandorius be valiutos
truksta_valiutos = 0
# Skaičiuojame Freedom24 sumų neatitikimus
neteisingos_f24_sumos = 0
# Skaičiuojame Trading212 sumų neatitikimus
neteisingos_t212_sumos = 0

# Pereiname per visus Freedom24 sandorius
for sandoris in f24_sandoriai:
    skirtumas = abs(sandoris[4] * sandoris[5] - sandoris[6])
    if skirtumas > 0.01:
        neteisingos_f24_sumos += 1

for sandoris in visi_sandoriai:
    if sandoris[7] is None:
        truksta_valiutos = truksta_valiutos + 1

if truksta_valiutos > 0:
    print ("DEMESIO: truksta valiutu!")

for sandoris in t212_sandoriai:
    skirtumas = abs(sandoris[4] * sandoris[5] - sandoris[6])
    if skirtumas > 0.01:
        neteisingos_t212_sumos += 1

# Įspėjame apie sandorių sumų neatitikimus
if neteisingos_t212_sumos > 0:
    print("Neteisingos T212 sumos:", neteisingos_t212_sumos)

if neteisingos_f24_sumos > 0:
    print("Neteisingos F24 sumos:", neteisingos_f24_sumos)

# Priskiriame komisinius Freedom24 sandoriams
for i in range(len(f24_numeriai)):

    # Paimame sandorio numerį ir datą
    numeris = str(f24_numeriai[i])
    data = f24_sandoriai[i][1].date()

    # Paimame konkretaus sandorio komisinius
    komisiniai = komisiniai_pagal_numeri.get(numeris)

    # Patvirtintiems sandoriams priskiriame nulinius komisinius
    if numeris in f24_be_komisiniu_valiutos and komisiniai is None:
        komisiniai = []

    # Jei kitam sandoriui trūksta komisinių duomenų
    if komisiniai is None:
        f24_sandoriai[i].append(None)
        continue

    # Kaupiame vieno sandorio komisinius eurais
    komisiniai_eur = 0

    for komisinis in komisiniai:

        mokestis = komisinis[0]
        valiuta = komisinis[1]

        # Konvertuojame komisinius į eurus
        try:
            komisiniai_eur += konvertuoti_i_eur(mokestis, valiuta, data, ecb_kursai)
        except ValueError:
            komisiniai_eur = None
            break

    # Išsaugome komisinius jų neapvalindami tarpiniuose skaičiavimuose.
    f24_sandoriai[i].append(komisiniai_eur)

# Trading 212 prekybos komisiniai yra nuliniai
for sandoris in t212_sandoriai:
    sandoris.append(0.0)

# ==================================================
# 8. BENDRO CSV FAILO GENERAVIMAS
# ==================================================

with open("bendri_sandoriai.csv", "w", encoding="utf-8-sig", newline="") as failas:
    rasytojas = csv.writer(failas)

    # Sukuriame bendros lentelės antraštes
    rasytojas.writerow(["Brokeris", "Data", "Instrumentas", "Operacija", "Kiekis", "Kaina", "Suma", "Valiuta", "Komisiniai EUR","Suma EUR", "Pinigų srautas EUR"])

    # Įrašome visus sandorius į CSV
    for sandoris in surikiuoti_sandoriai:
        # Paimame konvertavimui reikalingus sandorio duomenis
        valiuta = sandoris[7]
        suma = sandoris[6]
        pradine_data = sandoris[1].date()

        if valiuta == "USD":
            suma = float(suma)

        # Konvertuojame sandorio sumą į eurus
        try:
            suma_eur = konvertuoti_i_eur(suma, valiuta, pradine_data, ecb_kursai)

            if valiuta == "USD":
                suma_eur = round(suma_eur, 2)

        except ValueError:
            if valiuta == "USD":
                print("Nerastas ECB kursas:", pradine_data)

            suma_eur = None

        # Paimame sandoriui priskirtus komisinius eurais

        komisiniai_eur = sandoris[8]

        # Tikriname, ar turime visus reikalingus duomenis
        if suma_eur is None or komisiniai_eur is None:
            pinigu_srautas_eur = None

        # Pirkimo suma ir komisiniai mažina pinigų likutį
        elif sandoris[3] == "Pirkimas":
            pinigu_srautas_eur = round(-abs(float(suma_eur)) - komisiniai_eur, 2)

        # Pardavimo metu iš gautos sumos atimame komisinius
        elif sandoris[3] == "Pardavimas":
            pinigu_srautas_eur = round(abs(float(suma_eur)) - komisiniai_eur, 2)

        # Nežinomoms operacijoms srauto neskaičiuojame
        else:
            pinigu_srautas_eur = None

        # Į CSV įrašome sandorį ir papildomą EUR sumą
        rasytojas.writerow(sandoris + [suma_eur, pinigu_srautas_eur])

# ==================================================
# 9. CSV ANALIZĖ IR FINANSINIAI SKAIČIAVIMAI
# ==================================================
# Atidarome jau sukurtą bendrą CSV failą

with open("bendri_sandoriai.csv", "r", encoding="utf-8-sig", newline="") as failas:

    # Nuskaitome CSV pagal stulpelių pavadinimus
    skaitytuvas = csv.DictReader(failas)

    # Visas CSV eilutes išsaugome sąraše
    irasai = list(skaitytuvas)
    # Suskaičiuosime sandorius be EUR sumos
    tusti_eur = 0

for irasas in irasai:
    if not irasas["Suma EUR"].strip():
        tusti_eur += 1

# Patikriname pirkimų ir pardavimų pinigų srautus
neigiami_pirkimai = 0
teigiami_pardavimai = 0
klaidos = 0

# Einame per visus CSV įrašus
for irasas in irasai:

    # Paimame operaciją ir pinigų srautą
    operacija = irasas["Operacija"]
    srautas = irasas["Pinigų srautas EUR"]

    # Patikriname, ar srautas nėra tuščias
    if not srautas.strip():
        klaidos += 1
        continue

    srautas = float(srautas)

    # Pirkimo pinigų srautas turi būti neigiamas
    if operacija == "Pirkimas" and srautas < 0:
        neigiami_pirkimai += 1

    # Pardavimo pinigų srautas turi būti teigiamas
    elif operacija == "Pardavimas" and srautas > 0:
        teigiami_pardavimai += 1

    # Netinkamus ženklus suskaičiuojame kaip klaidas
    else:
        klaidos += 1

# Sukuriame komisinių skaitiklius
visi_komisiniai_eur = 0
tusti_komisiniai = 0
sandoriai_su_komisiniais = 0
sandoriai_be_komisiniu = 0

# Patikriname visų sandorių komisinius
for irasas in irasai:

    mokestis = irasas["Komisiniai EUR"]

    # Tikriname, ar nėra tuščių reikšmių
    if not mokestis.strip():
        tusti_komisiniai += 1
        continue

    mokestis = float(mokestis)

    # Kaupiame bendrą komisinių sumą
    visi_komisiniai_eur += mokestis

    # Suskaičiuojame sandorius pagal komisinius
    if mokestis > 0:
        sandoriai_su_komisiniais += 1
    elif mokestis == 0:
        sandoriai_be_komisiniu += 1

pirkimai_eur = 0
pardavimai_eur = 0
csv_srautas_eur = 0

# Kaupiame pirkimų, pardavimų ir pinigų srautų sumas eurais
for irasas in irasai:

    if irasas["Operacija"] == "Pirkimas":
        pirkimai_eur = pirkimai_eur + float(irasas["Suma EUR"])
    elif irasas["Operacija"] ==  "Pardavimas":
         pardavimai_eur = pardavimai_eur + float(irasas["Suma EUR"])
    csv_srautas_eur += float(irasas["Pinigų srautas EUR"])
bendras_srautas_eur = pardavimai_eur - pirkimai_eur - visi_komisiniai_eur

# Apskaičiuojame skirtumą tarp dviejų metodų
skirtumas = abs(bendras_srautas_eur - csv_srautas_eur)

# Suskaičiuojame Freedom24 pirkimus ir pardavimus
pirkimu_kiekis, pardavimu_kiekis = skaiciuoti_operacijas(f24_sandoriai)

# Suskaičiuojame Trading 212 pirkimus ir pardavimus
t212_pirkimai, t212_pardavimai = skaiciuoti_operacijas(t212_sandoriai)

t212_viso_sandoriu = t212_pirkimai + t212_pardavimai

# Apskaičiuojame abiejų brokerių pozicijų savikainą
f24_savikaina = skaiciuoti_savikaina(f24_sandoriai)
t212_savikaina = skaiciuoti_savikaina(t212_sandoriai)

# Apskaičiuojame abiejų brokerių realizuotą P/L
f24_realizuotas_pl = skaiciuoti_realizuota_pl(f24_savikaina)
t212_realizuotas_pl = skaiciuoti_realizuota_pl(t212_savikaina)

# Apskaičiuojame bendrą abiejų brokerių realizuotą P/L
bendras_realizuotas_pl_eur = f24_realizuotas_pl + t212_realizuotas_pl

# Apskaičiuojame t212 kapitalą, mokesčius, cashback
t212_inasai_eur, t212_isemimai_eur, t212_korteles_islaidos_eur, t212_grynieji_eur, t212_korteles_grazinimai_eur, t212_cashback_eur, t212_palukanos_eur, t212_korteles_mokestis_eur = skaiciuoti_t212_kapitala("t212_operacijos.csv")
# Apskaičiuojame t212 grynąjį kapitalą 
t212_grynasis_kapitalas_eur = (t212_inasai_eur - t212_isemimai_eur - t212_korteles_islaidos_eur - t212_grynieji_eur) + t212_korteles_grazinimai_eur

#Skaičiuojame bendra kapitalą
Bendras_grynasis_kapitalas_eur = f24_grynasis_kapitalas_eur + t212_grynasis_kapitalas_eur

# Rankiniu būdu atnaujiname faktinius brokerių pinigų likučius
f24_laisvi_pinigai_eur = args.f24_cash if args.live else 0.0
t212_laisvi_pinigai_eur = args.t212_cash if args.live else 10.0
bendri_laisvi_pinigai_eur = f24_laisvi_pinigai_eur + t212_laisvi_pinigai_eur

# ==================================================
# 10. PORTFELIO ANALIZĖ
# ==================================================

# Sukuriame žodyną portfelio rinkos duomenims
t212_portfelis = {}
# Apskaičiuojame abiejų brokerių uždarytas pozicijas
f24_uzdarytos = skaiciuoti_uzdarytas_pozicijas(f24_sandoriai)
t212_uzdarytos = skaiciuoti_uzdarytas_pozicijas(t212_sandoriai)

with open("t212_portfelis.csv", "r", encoding="utf-8-sig", newline="") as failas:
    skaitytuvas = csv.DictReader(failas)

    for eilute in skaitytuvas:
        # Paimame portfelio rinkos duomenis
        ticker = eilute["Slice"]
        if ticker == "Total":
            continue

        # Paimame portfelio rinkos vertę, kiekį ir brokerio savikainą
        rinkos_verte = float(eilute["Value"])
        brokerio_kiekis = float(eilute["Owned quantity"])
        brokerio_savikaina = float(eilute["Invested value"])
        # Išsaugome instrumento portfelio duomenis
        t212_portfelis[ticker] = {
            "rinkos_verte": rinkos_verte,
            "brokerio kiekis": brokerio_kiekis,
            "brokerio_savikaina": brokerio_savikaina,
        }

# Sukuriame žodyną portfelio rodikliams kaupti
t212_rodikliai = {}

# Apskaičiuojame bendrą portfelio rinkos vertę
bendra_rinkos_verte = sum(
    duomenys["rinkos_verte"] for duomenys in t212_portfelis.values()
)
# Pereiname per portfelio instrumentus
for ticker, duomenys in t212_portfelis.items():
    rinkos_verte = duomenys["rinkos_verte"]
    kiekis = t212_savikaina[ticker]["kiekis"]
    savikaina_eur = t212_savikaina[ticker]["savikaina"]
    # Paimame brokerio nurodytą vienetų kiekį
    brokerio_kiekis = duomenys["brokerio kiekis"]
    kiekio_skirtumas = abs(kiekis - brokerio_kiekis)
    # Tikriname, ar mūsų vienetų kiekis sutampa su brokerio duomenimis
    if kiekio_skirtumas > 0.00000001:
        raise ValueError(f"Nesutampa {ticker} vienetų kiekis")
    if kiekis > 0:
        # Apskaičiuojame nerealizuotą pelną arba nuostolį
        rinkos_kaina = rinkos_verte/kiekis
        pl_eur = rinkos_verte - savikaina_eur
    # Apskaičiuojame nerealizuotą grąžą procentais
    if savikaina_eur > 0:
        pl_procentais = pl_eur/savikaina_eur * 100
        portfelio_svoris = rinkos_verte/bendra_rinkos_verte * 100
        # Išsaugome apskaičiuotus instrumento rodiklius
        t212_rodikliai[ticker] = {
            "kiekis": kiekis,
            "savikaina": savikaina_eur,
            "rinkos_verte": rinkos_verte,
            "rinkos_kaina": rinkos_kaina,
            "pl_eur": pl_eur,
            "pl_procentais": pl_procentais,
            "portfelio_svoris": portfelio_svoris
        }

# Apskaičiuojame bendrą portfelio savikainą
bendra_portfelio_savikaina = sum(
    duomenys["savikaina"] for duomenys in t212_rodikliai.values()
)
# Apskaičiuojame bendrą nerealizuotą P/L
bendras_pl_eur = bendra_rinkos_verte - bendra_portfelio_savikaina
# Apskaičiuojame bendrą procentinę grąžą
if bendra_portfelio_savikaina > 0:
    bendras_pl_procentais = bendras_pl_eur/bendra_portfelio_savikaina * 100
else:
    bendras_pl_procentais = None

# Patikriname, ar visos atviros pozicijos yra portfelio eksporte
for ticker, duomenys in t212_savikaina.items():
    if duomenys["kiekis"] > 0 and ticker not in t212_portfelis:
        raise ValueError(f"Portfelio eksporte trūksta {ticker}")

# Apskaičiuojame bendrą realizuotą ir nerealizuotą P/L
bendras_prekybos_pl_eur = bendras_realizuotas_pl_eur + bendras_pl_eur

# Apskaičiuojame bendrą investavimo rezultatą
bendras_investavimo_rezultatas_eur = bendras_prekybos_pl_eur + neto_dividendai_eur - kiti_mokesciai_eur
# Apskaičiuojame bendrą turto vertę, įskaitant laisvus pinigus
bendra_turto_verte_eur = bendra_rinkos_verte + bendri_laisvi_pinigai_eur

kapitalo_prieaugis_eur = bendra_turto_verte_eur - Bendras_grynasis_kapitalas_eur

# Apskaičiuojame atskirų brokerių finansinius rezultatus
f24_finansinis_rezultatas_eur =  f24_laisvi_pinigai_eur - f24_grynasis_kapitalas_eur
t212_finansinis_rezultatas_eur = bendra_rinkos_verte + t212_laisvi_pinigai_eur - t212_grynasis_kapitalas_eur

# Apskaičiuojame bendrą investavimo procentinę grąžą
if Bendras_grynasis_kapitalas_eur > 0:
    kapitalo_prieaugis_procentais = kapitalo_prieaugis_eur/Bendras_grynasis_kapitalas_eur * 100
else: 
    kapitalo_prieaugis_procentais = None

# ==================================================
# 11. VALIUTOS KEITIMO KAŠTŲ ANALIZĖ
# ==================================================

# Kaupiame valiutos keitimo rezultatus
valiutos_keitimo_istorija = []

# Nuskaitome Freedom24 valiutos keitimus
with open("f24_keitimai.csv", "r", encoding="utf-8-sig", newline="") as failas:
    skaitytuvas = csv.DictReader(failas)

    for eilute in skaitytuvas:
        data = datetime.fromisoformat(eilute["Data"])
        valiutu_pora = eilute["Valiutu pora"]
        kiekis = float(eilute["Kiekis"])
        faktinis_kursas = float(eilute["Kursas"])
        gauta_suma = float(eilute["Suma"])
        gauta_valiuta = eilute["Gauta valiuta"]
        # Randame sandorio dienos ECB valiutos kursą
        kursas_ecb = rasti_ecb_kursa(data.date(), ecb_kursai)
        # Patikriname, ar ECB kursas rastas
        if kursas_ecb is None:
            raise ValueError(f"Nerastas ECB kursas: {data}")
        # Apskaičiuojame teorinę keitimo sumą pagal ECB kursą
        if valiutu_pora == "USD/EUR":
            teorine_suma = kiekis / kursas_ecb
            keitimo_kastai_eur = teorine_suma - gauta_suma
        # Apskaičiuojame teorinę USD sumą pagal ECB kursą
        elif valiutu_pora == "EUR/USD":
            teorine_suma = kiekis * kursas_ecb
            keitimo_kastai_eur = (teorine_suma - gauta_suma) / kursas_ecb
        else:
            raise ValueError(f"Neatpažinta valiutų pora: {valiutu_pora}")
        # Išsaugome valiutos keitimo duomenis
        valiutos_keitimo_istorija.append({
            "data": data,
            "valiutu_pora": valiutu_pora,
            "kiekis": kiekis,
            "faktinis_kursas": faktinis_kursas,
            "kursas_ecb": kursas_ecb,
            "gauta_suma": gauta_suma,
            "gauta_valiuta": gauta_valiuta,
            "teorine_suma": teorine_suma,
            "keitimo_kastai_eur": keitimo_kastai_eur,
        })
# Kaupiame bendrus numanomus valiutos keitimo kaštus
bendri_keitimo_kastai_eur = 0

# Kaupiame konvertuotas ir gautas valiutų sumas
konvertuota_usd = 0
gauta_eur = 0

konvertuota_eur = 0
gauta_usd = 0

# Kaupiame bendrą keitimų apyvartą eurais
keitimu_apyvarta_eur = 0

for keitimas in valiutos_keitimo_istorija:
    bendri_keitimo_kastai_eur += keitimas["keitimo_kastai_eur"]
    # Kaupiame sumas pagal valiutos keitimo kryptį
    if keitimas["valiutu_pora"] == "USD/EUR":
        konvertuota_usd += keitimas["kiekis"]
        gauta_eur += keitimas["gauta_suma"]
        keitimu_apyvarta_eur += keitimas["teorine_suma"]
        usd_suma_eur = keitimas["kiekis"] / keitimas["kursas_ecb"]
        f24_usd_srautas_eur -= usd_suma_eur
    elif keitimas["valiutu_pora"] == "EUR/USD":
        konvertuota_eur += keitimas["kiekis"]
        gauta_usd += keitimas["gauta_suma"]
        keitimu_apyvarta_eur += keitimas["kiekis"]
        usd_suma_eur = keitimas["gauta_suma"] / keitimas["kursas_ecb"]
        f24_usd_srautas_eur += usd_suma_eur

# Apskaičiuojame santykinį valiutos keitimo nuokrypį nuo ECB
if keitimu_apyvarta_eur > 0:
    keitimo_kastai_procentais = bendri_keitimo_kastai_eur / keitimu_apyvarta_eur * 100
else:
    keitimo_kastai_procentais = 0

# Apskaičiuojame investavimo rezultatą įvertinus FX nuokrypį
rezultatas_po_fx_eur = bendras_investavimo_rezultatas_eur - bendri_keitimo_kastai_eur


# Apskaičiuojame USD laikymo rezultatą, kai galutinis USD likutis lygus nuliui
f24_valiutos_laikymo_rezultatas_eur = -f24_usd_srautas_eur

bendras_finansinis_rezultatas_eur = rezultatas_po_fx_eur + t212_cashback_eur + t212_palukanos_eur + f24_valiutos_laikymo_rezultatas_eur- t212_korteles_mokestis_eur

# ==================================================
# 12. KONTROLINIAI SKAIČIAVIMAI IR VALIDACIJA
# ==================================================

# Nepriklausomai patikriname realizuotą P/L
kontrolinis_realizuotas_pl = csv_srautas_eur + bendra_portfelio_savikaina
# Apskaičiuojame realizuoto P/L kontrolinį skirtumą
realizuoto_pl_skirtumas = abs(kontrolinis_realizuotas_pl - bendras_realizuotas_pl_eur)

# Kaupiame bendrą portfelio procentinį svorį
bendras_portfelio_svoris = sum(
    duomenys["portfelio_svoris"] for duomenys in t212_rodikliai.values()
)
# Apskaičiuojame portfelio svorio nuokrypį nuo 100 %
portfelio_svorio_skirtumas = abs(100 - bendras_portfelio_svoris)

# Kaupiame brokerio nurodytą portfelio savikainą
bendra_brokerio_savikaina = sum(
    duomenys["brokerio_savikaina"] for duomenys in t212_portfelis.values()
)
# Palyginame apskaičiuotą savikainą su brokerio duomenimis
savikainos_skirtumas = abs( bendra_brokerio_savikaina - bendra_portfelio_savikaina)

# Skaičiuojame instrumentus, kurių savikaina nesutampa
savikainos_klaidos = 0

for ticker, duomenys in t212_portfelis.items():
    brokerio_savikaina = duomenys["brokerio_savikaina"]
    musu_savikaina = t212_savikaina[ticker]["savikaina"]
    # Skaičiuojame savikainos neatitikimus
    if abs(brokerio_savikaina - musu_savikaina) > 0.02:
        savikainos_klaidos += 1

# Tikriname kapitalo prieaugio ir finansinio rezultato skirtumą

kapitalo_skirtumas_eur = abs(kapitalo_prieaugis_eur - bendras_finansinis_rezultatas_eur)

# ==================================================
# 13. GALUTINĖ REZULTATŲ SUVESTINĖ
# ==================================================

# Išvedame Freedom24 sandorių statistiką
spausdinti_antraste("FREEDOM24 SANDORIŲ STATISTIKA")

print(f"{'Pirkimų skaičius:':<35}{pirkimu_kiekis:>15}")
print(f"{'Pardavimų skaičius:':<35}{pardavimu_kiekis:>15}")
print(f"{'Valiutos keitimai:':<35}{valiutos_keitimai:>15}")
print(f"{'Iš viso sandorių:':<35}{len(f24_sandoriai):>15}")

# Išvedame valiutos keitimų statistiką
spausdinti_antraste("VALIUTOS KEITIMO STATISTIKA")

print(f"{'EUR/USD:':<35}{keitimai_pagal_krypti['EUR/USD']:>15}")
print(f"{'USD/EUR:':<35}{keitimai_pagal_krypti['USD/EUR']:>15}")
print(f"{'Iš viso keitimų:':<35}{valiutos_keitimai:>15}")

print(f"{'Konvertuota USD:':<35}{konvertuota_usd:>15.2f} USD")
print(f"{'Gauta EUR:':<35}{gauta_eur:>15.2f} EUR")

print(f"{'Konvertuota EUR:':<35}{konvertuota_eur:>15.2f} EUR")
print(f"{'Gauta USD:':<35}{gauta_usd:>15.2f} USD")

print(f"{'Bendra keitimų apyvarta:':<35}{keitimu_apyvarta_eur:>15.2f} EUR")
print(f"{'Numatomi keitimo kaštai:':<35}{bendri_keitimo_kastai_eur:>15.2f} EUR")
print(f"{'Nuokrypis nuo ECB:':<35}{keitimo_kastai_procentais:>15.2f} %")
print(f"{'USD laikymo rezultatas:':<35}{f24_valiutos_laikymo_rezultatas_eur:>+15.2f} EUR")

# Išvedame Trading 212 sandorių statistiką
spausdinti_antraste("TRADING 212 SANDORIŲ STATISTIKA")

print(f"{'Pirkimų skaičius:':<35}{t212_pirkimai:>15}")
print(f"{'Pardavimų skaičius:':<35}{t212_pardavimai:>15}")
print(f"{'Iš viso sandorių:':<35}{t212_viso_sandoriu:>15}")

# Išvedame bendrą abiejų brokerių sandorių statistiką
spausdinti_antraste("BENDRA SANDORIŲ STATISTIKA")

print(f"{'Pirkimų skaičius:':<35}{pirkimu_kiekis + t212_pirkimai:>15}")
print(f"{'Pardavimų skaičius:':<35}{pardavimu_kiekis + t212_pardavimai:>15}")
print(f"{'Iš viso sandorių:':<35}{len(visi_sandoriai):>15}")

# Išvedame Trading 212 atvirų pozicijų suvestinę
spausdinti_antraste("TRADING 212 ATVIRŲ POZICIJŲ SUVESTINĖ")

bendra_savikaina = 0

# Išvedame portfelio lentelės stulpelių pavadinimus
print(f"{'ETF':<8}{'Vienetai':>12}{'Vid. kaina':>12}"
    f"{'Savikaina':>12}{'Rinkos kaina':>15}{'Vertė':>12}"
    f"{'P/L EUR':>12}{'P/L %':>10}{'Svoris %':>10}")

# Pereiname per visus portfelio instrumentus
for ticker, duomenys in t212_rodikliai.items():
    kiekis = duomenys["kiekis"]
    savikaina_eur = duomenys["savikaina"]
    rinkos_kaina = duomenys["rinkos_kaina"]
    rinkos_verte = duomenys["rinkos_verte"]
    pl_eur = duomenys["pl_eur"]
    pl_procentais = duomenys["pl_procentais"]
    portfelio_svoris = duomenys["portfelio_svoris"]

    # Išvedame atviros pozicijos rodiklius
    if kiekis > 0:
        bendra_savikaina += savikaina_eur
        vidutine_kaina_eur = savikaina_eur / kiekis

        print(f"{ticker:<8}{kiekis:>12.4f}{vidutine_kaina_eur:>12.2f}"
            f"{savikaina_eur:>12.2f}{rinkos_kaina:>15.2f}{rinkos_verte:>12.2f}"
            f"{pl_eur:>+12.2f}{pl_procentais:>+10.2f}{portfelio_svoris:>10.2f}")

# Išvedame bendrus portfelio rodiklius
print("-" * 103)
print(f"{'Bendra savikaina:':<35}{bendra_savikaina:>15.2f} EUR")
print(f"{'Bendra rinkos vertė:':<35}{bendra_rinkos_verte:>15.2f} EUR")
print(f"{'Nerealizuotas P/L:':<35}{bendras_pl_eur:>15.2f} EUR")
print(f"{'Nerealizuotas P/L %:':<35}{bendras_pl_procentais:>15.2f} %")

# Išvedame abiejų brokerių uždarytų pozicijų istoriją
spausdinti_uzdarytas_pozicijas("FREEDOM24 UŽDARYTOS POZICIJOS", f24_uzdarytos)
spausdinti_uzdarytas_pozicijas("TRADING 212 UŽDARYTOS POZICIJOS", t212_uzdarytos)

# Apskaičiuojame bendrą uždarytų pozicijų rezultatą
visos_uzdarytos = f24_uzdarytos + t212_uzdarytos

bendras_uzdarytu_pl = sum(
    pozicija["realizuotas_pl_eur"] for pozicija in visos_uzdarytos
)

# Išvedame bendrą finansinę suvestinę
spausdinti_antraste("FINANSINĖ SUVESTINĖ")

print(f"{'Pirkimai:':<35}{pirkimai_eur:>15.2f} EUR")
print(f"{'Pardavimai:':<35}{pardavimai_eur:>15.2f} EUR")
print(f"{'Komisiniai:':<35}{visi_komisiniai_eur:>15.2f} EUR")
print(f"{'Bendras pinigų srautas:':<35}{bendras_srautas_eur:>15.2f} EUR")
print(f"{'CSV pinigų srautas:':<35}{csv_srautas_eur:>15.2f} EUR")

print(f"{'Uždarytų pozicijų P/L:':<35}{bendras_uzdarytu_pl:>15.2f} EUR")
print(f"{'Freedom24 realizuotas P/L:':<35}{f24_realizuotas_pl:>15.2f} EUR")
print(f"{'Trading 212 realizuotas P/L:':<35}{t212_realizuotas_pl:>15.2f} EUR")
print(f"{'Bendras realizuotas P/L:':<35}{bendras_realizuotas_pl_eur:>15.2f} EUR")

print(f"{'Investavimo rezultatas:':<35}{bendras_investavimo_rezultatas_eur:>15.2f} EUR")
print(f"{'Rezultatas įvertinus FX nuokrypį:':<35}{rezultatas_po_fx_eur:>15.2f} EUR")
print(f"{'Kontrolinis realizuotas P/L:':<35}{kontrolinis_realizuotas_pl:>15.2f} EUR")

# Išvedame komisinių ir kitų brokerio mokesčių suvestinę
spausdinti_antraste("KOMISINIŲ SUVESTINĖ")

print(f"{'Komisiniai EUR:':<35}{komisiniu_sumos['EUR']:>15.2f} EUR")
print(f"{'Komisiniai USD:':<35}{komisiniu_sumos['USD']:>15.2f} USD")
print(f"{'Bendra komisinių suma EUR:':<35}{visi_komisiniai_eur:>15.2f} EUR")
print(f"{'Sandoriai su komisiniais:':<35}{sandoriai_su_komisiniais:>15}")
print(f"{'Sandoriai be komisinių:':<35}{sandoriai_be_komisiniu:>15}")
print(f"{'Kiti brokerio mokesčiai:':<35}{kiti_mokesciai_eur:>15.2f} EUR")

# Išvedame dividendų ir mokesčių suvestinę
spausdinti_antraste("DIVIDENDŲ IR MOKESČIŲ SUVESTINĖ")

print(f"{'Dividendų operacijos:':<35}{dividendu_kiekis:>15}")

# Dividendai ir mokesčiai originalia valiuta
spausdinti_antraste("ORIGINALI VALIUTA")

print(f"{'Bruto dividendai USD:':<35}{dividendu_sumos['USD']:>15.2f} USD")
print(f"{'Dividendų mokesčiai:':<35}{dividendu_mokesciai:>15.2f} USD")
print(f"{'Neto dividendai USD:':<35}{neto_dividendai:>15.2f} USD")

# Dividendai ir mokesčiai konvertuoti į eurus
spausdinti_antraste("KONVERTUOTA PAGAL ECB")

print(f"{'Bruto dividendai:':<35}{bruto_dividendai_eur:>15.2f} EUR")
print(f"{'Dividendų mokesčiai:':<35}{dividendu_mokesciai_eur:>15.2f} EUR")
print(f"{'Neto dividendai:':<35}{neto_dividendai_eur:>15.2f} EUR")

# Parodome Freedom24 kapitalo suvestinę
spausdinti_antraste("FREEDOM24 KAPITALO SUVESTINĖ")

print(f"{'Įnašai:':<35}{f24_inasai_eur:>15.2f} EUR")
print(f"{'Išėmimai:':<35}{f24_isemimai_eur:>15.2f} EUR")
print(f"{'Grynasis įneštas kapitalas:':<35}{f24_grynasis_kapitalas_eur:>15.2f} EUR")

# Parodome Trading212 kapitalo suvestinę
spausdinti_antraste("TRADING212 KAPITALO SUVESTINĖ")

print(f"{'Įnašai:':<35}{t212_inasai_eur:>15.2f} EUR")
print(f"{'Išėmimai:':<35}{t212_isemimai_eur:>15.2f} EUR")
print(f"{'Kortės išlaidos:':<35}{t212_korteles_islaidos_eur:>15.2f} EUR")
print(f"{'Grynųjų išėmimai:':<35}{t212_grynieji_eur:>15.2f} EUR")
print(f"{'Kortelės grąžinimai:':<35}{t212_korteles_grazinimai_eur:>15.2f} EUR")
print(f"{'Cashback pajamos:':<35}{t212_cashback_eur:>15.2f} EUR")
print(f"{'Palūkanos:':<35}{t212_palukanos_eur:>15.2f} EUR")
print(f"{'T212 kortelės mokestis:':<35}{t212_korteles_mokestis_eur:>15.2f} EUR")
print(f"{'Grynasis kapitalas:':<35}{t212_grynasis_kapitalas_eur:>15.2f} EUR")

# Parodome abiejų brokerių kapitalo judėjimą
spausdinti_antraste("KAPITALO JUDĖJIMAS")

print(f"{'Freedom24 įnašai minus išėmimai:':<35}{f24_grynasis_kapitalas_eur:>+15.2f} EUR")
print(f"{'Trading212 įnašai minus išėmimai:':<35}{t212_grynasis_kapitalas_eur:>+15.2f} EUR")
print(f"{'Grynasis įneštas kapitalas:':<35}{Bendras_grynasis_kapitalas_eur:>15.2f} EUR")

# Parodome dabartinę investicijų ir pinigų vertę
spausdinti_antraste("DABARTINĖ TURTO VERTĖ")

print(f"{'Investicijų rinkos vertė:':<35}{bendra_rinkos_verte:>15.2f} EUR")
print(f"{'Laisvų pinigų likutis:':<35}{bendri_laisvi_pinigai_eur:>15.2f} EUR")
print(f"{'Bendra turto vertė:':<35}{bendra_turto_verte_eur:>15.2f} EUR")

# Parodome bendrą finansinį rezultatą
spausdinti_antraste("BENDRAS FINANSINIS REZULTATAS")

print(f"{'Freedom24 finansinis rezultatas:':<35}{f24_finansinis_rezultatas_eur:>+15.2f} EUR")
print(f"{'Trading212 finansinis rezultatas:':<35}{t212_finansinis_rezultatas_eur:>+15.2f} EUR")

print(f"{'Bendras kapitalo prieaugis:':<35}{kapitalo_prieaugis_eur:>+15.2f} EUR")

if kapitalo_prieaugis_procentais is not None:
    print(f"{'Prieaugis nuo grynųjų įnašų:':<35}{kapitalo_prieaugis_procentais:>+15.2f} %")
else:
    print(f"{'Prieaugis nuo grynųjų įnašų:':<35}{'Netaikoma':>15}")

    # Parodome kapitalo kontrolinių skaičiavimų rezultatus
spausdinti_antraste("KAPITALO VALIDACIJA")

print(f"{'Rezultatas pagal turto vertę:':<35}{kapitalo_prieaugis_eur:>+15.2f} EUR")
print(f"{'Rezultatas pagal operacijas:':<35}{bendras_finansinis_rezultatas_eur:>+15.2f} EUR")
print(f"{'Kontrolinis neatitikimas:':<35}{kapitalo_skirtumas_eur:>15.2f} EUR")

# Nepriklausomai atkuriame Freedom24 valiutų likučius
f24_likuciai = skaiciuoti_f24_likucius(
    operaciju_lapas,
    f24_sandoriai,
    valiutos_keitimo_istorija
)

# Parodome apskaičiuotus Freedom24 valiutų likučius
print(f"{'F24 EUR likutis:':<35}{f24_likuciai['EUR']:>15.2f} EUR")
print(f"{'F24 USD likutis:':<35}{f24_likuciai['USD']:>z15.2f} USD")

# Parodome duomenų kokybės patikrinimo rezultatus
spausdinti_antraste("DUOMENŲ VALIDACIJA")

# Išvedame duomenų kokybės rodiklius
print(f"{'Trūkstamos EUR sumos:':<35}{tusti_eur:>15}")
print(f"{'Trūkstami komisiniai:':<35}{tusti_komisiniai:>15}")
print(f"{'Pinigų srauto klaidos:':<35}{klaidos:>15}")

# Išvedame kontrolinių skaičiavimų skirtumus
print(f"{'Pinigų srauto skirtumas:':<35}{skirtumas:>15.4f} EUR")
print(f"{'Realizuoto P/L skirtumas:':<35}{realizuoto_pl_skirtumas:>15.4f} EUR")
print(f"{'Bendras portfelio svoris:':<35}{bendras_portfelio_svoris:>15.2f} %")
print(f"{'Bendras savikainos skirtumas:':<35}{savikainos_skirtumas:>15.4f} EUR")
print(f"{'Savikainos neatitikimai:':<35}{savikainos_klaidos:>15}")

# Patikriname visus pagrindinius validacijos kriterijus
if (
    tusti_eur == 0
    and tusti_komisiniai == 0
    and klaidos == 0
    and skirtumas < 0.01
    and realizuoto_pl_skirtumas < 0.02
    and portfelio_svorio_skirtumas < 0.01
    and savikainos_skirtumas < 0.02
    and savikainos_klaidos == 0
):
    print("\nSTATUSAS: Validacija sėkminga")
else:
    print("\nSTATUSAS: Aptikta duomenų klaidų")

# Atskirai tikriname kapitalo skaičiavimų sutapimą
if kapitalo_skirtumas_eur <= 0.01:
    print("Kapitalo patikra: sėkminga")
else:
    print("Kapitalo patikra: aptiktas neatitikimas")
