from datetime import date
import requests
import csv
import math
import time

# Nuskaitome vietinę ECB kopiją ir grąžiname jos tekstą
def nuskaityti_ecb_kopija(failo_vardas):
    with open(failo_vardas, "r", encoding="utf-8-sig") as failas:
        return failas.read()

# Išsaugome ECB duomenis vietiniame CSV faile
def issaugoti_ecb_kopija(failo_vardas, tekstas):
    with open(failo_vardas, "w", encoding="utf-8-sig", newline="") as failas:
        failas.write(tekstas)

# Apdorojame CSV tekstą ir grąžiname patikrintą ECB kursų žodyną
def apdoroti_ecb_duomenis(tekstas):
    # Padalijame gautą CSV tekstą į atskiras eilutes
    eilutes = tekstas.splitlines()
    skaitytuvas = csv.DictReader(eilutes)

    # Gauname CSV stulpelių pavadinimus
    stulpeliai = skaitytuvas.fieldnames or []

    # Tikriname, ar yra reikalingi CSV stulpeliai
    if "TIME_PERIOD" not in stulpeliai or "OBS_VALUE" not in stulpeliai:
        print("Trūksta reikalingų ECB CSV stulpelių")
        raise SystemExit(1)

    # Sukuriame žodyną ECB valiutų kursams kaupti
    ecb_kursai = {}

    for eilute in skaitytuvas:
        data = eilute["TIME_PERIOD"]
        # Bandome valiutos kursą konvertuoti į skaičių
        try:
            kursas = float(eilute["OBS_VALUE"])
        except (ValueError, TypeError):
            print("Netinkamas ECB kursas:", data)
            raise SystemExit(1)
        # Tikriname, ar valiutos kursas yra teigiamas
        if kursas <= 0 or not math.isfinite(kursas):
            print("Netinkamas ECB kursas:", data, kursas)
            raise SystemExit(1)
        #Išsaugome patikrintą ECB kursą pagal datą

        ecb_kursai[data] = kursas

    # Tikriname, ar gavome valiutų kursų duomenis
    if not ecb_kursai:
        print("Tuščias ECB žodynas")
        raise SystemExit(1)

    # Grąžiname patikrintą valiutų kursų žodyną
    return ecb_kursai

    # Gauname ECB duomenis iš API arba vietinės kopijos
def gauti_ecb_duomenis(url, parametrai, cache_failas, max_bandymu, laukimo_laikas):

    # Paruošiame kintamąjį CSV duomenims saugoti
    csv_tekstas = None

    # Nurodome, ar duomenys gauti iš API
    gauta_is_api = False

    # Kartojame užklausą iki 3 kartų
    for bandymas in range(1, max_bandymu + 1):

        # Rodome dabartinio bandymo numerį
        print(f"ECB API bandymas: {bandymas}/{max_bandymu}")

        try:
            # Siunčiame užklausą ECB serveriui
            atsakymas = requests.get(url, params=parametrai, timeout= 60 )

            # Tikriname HTTP klaidas
            atsakymas.raise_for_status()

            # Išsaugome API atsakymo tekstą ir pažymime duomenų šaltinį
            csv_tekstas = atsakymas.text
            gauta_is_api = True

            # Jeigu pavyko, daugiau bandymų nereikia
            break

        except requests.exceptions.RequestException as klaida:
            print("Nepavyko gauti ECB duomenų:", klaida)

            # Tikriname, ar dar liko bandymų
            if bandymas < max_bandymu:
                print("Laukiame prieš kitą bandymą...")
                time.sleep(laukimo_laikas)

            # Jeigu išnaudojome visus bandymus
            else:
                print("Visi bandymai nepavyko.")
                # Po trijų nesėkmingų API bandymų skaitome vietinę kopiją
                try:
                    csv_tekstas = nuskaityti_ecb_kopija(cache_failas)
                except (OSError, UnicodeError) as klaida:
                    print("Nepavyko nuskaityti ECB kopijos:", klaida)
                    raise SystemExit(1)
                
    # Grąžiname CSV duomenis ir informaciją apie jų šaltinį
    return csv_tekstas, gauta_is_api


# Paruošiame ECB API užklausos parametrus
def sukurti_ecb_parametrus(pradzios_data):
    # Automatiškai nustatome šiandienos datą ECB užklausai
    pabaigos_data = date.today().isoformat()

    parametrai = {
            "startPeriod": pradzios_data,
            "endPeriod": pabaigos_data,
            "format": "csvdata"
}
    # Grąžiname paruoštus API užklausos parametrus
    return parametrai

# Valdome visą ECB valiutų kursų gavimo ir apdorojimo procesą
def uzkrauti_ecb_kursus(pradzios_data):

    # Nurodome vietinės ECB duomenų kopijos failą
    cache_failas = "ecb_kursai_cache.csv"

    url = "https://data-api.ecb.europa.eu/service/data/EXR/D.USD.EUR.SP00.A"
    # Paruošiame ECB užklausą visam investavimo laikotarpiui
    parametrai = sukurti_ecb_parametrus(pradzios_data)
    # Nustatome bandymų skaičių ir laukimo trukmę
    max_bandymu = 3
    laukimo_laikas = 3


    # Gauname ECB duomenis iš API arba vietinės kopijos
    csv_tekstas, gauta_is_api = gauti_ecb_duomenis(
        url,
        parametrai,
        cache_failas,
        max_bandymu,
        laukimo_laikas
    )

    # Apdorojame CSV tekstą ir išsaugome patikrintą kursų žodyną
    ecb_kursai = apdoroti_ecb_duomenis(csv_tekstas)

    print("ECB valiutų kursų nuskaitymas sėkmingas")
    print("Gauta valiutų kursų:", len(ecb_kursai))
    # Nustatome pirmąją ir paskutinę gautų kursų datas
    pirma_data = min(ecb_kursai)
    paskutine_data = max(ecb_kursai)
    print("Pirmoji data: ", pirma_data)
    print("Paskutinė data: ", paskutine_data)
    # Išsaugome patikrintus ECB duomenis vietiniame faile
        # Kopiją atnaujiname tik gavę patikrintus duomenis iš API
    if gauta_is_api:
        issaugoti_ecb_kopija(cache_failas, csv_tekstas)
        print("Vietinė ECB kopija atnaujinta.")
    else:
        print("Naudojame anksčiau išsaugotą ECB kopiją.")

    # Grąžiname paruoštą ECB valiutų kursų žodyną
    return ecb_kursai

# Vykdome tik tada, kai failas paleidžiamas tiesiogiai
if __name__ == "__main__":
    # Užkrauname ECB kursus visam investavimo laikotarpiui
    ecb_kursai = uzkrauti_ecb_kursus("2024-07-25")


