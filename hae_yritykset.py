from openpyxl import Workbook
import requests
import time
import re

# ======================
# ASETUKSET
# ======================

#Google maps avain, googel sallii tällä yritystietojen hakemista

API_KEY = "XXXX"

#lista kaupungeista, lisää tai poista tarpeen mukaan
KAUPUNGIT = [
    "Turku", "Kaarina", "Raisio", "Naantali", "Lieto",
    "Paimio", "Salo", "Uusikaupunki", "Loimaa",
    "Parainen", "Masku", "Nousiainen", "Mynämäki",
    "Rusko", "Aura", "Koski Tl", "Marttila",
    "Sauvo", "Kemiönsaari", "Taivassalo",
    "Vehmaa", "Pyhäranta", "Laitila", "Oripää"
]
#Ammattialat, joilla haku tehdään googlessa
#Jokainen ammattiala haetaan erikseen jokaisesta kaupungista.
AMMATTIALA_HAUT = [
    "fysioterapeutti",
    "fysioterapia",
    "osteopaatti",
    "hieronta",
    "urheiluhieronta"
]
# Googlen teknisten "types"-arvojen muunnos selkokielisiksi ammattialoiksi.
# Tämä varmistaa, että Excelissä ammattiala on ymmärrettävä.
AMMATTIALA_MAP = {
    "physiotherapist": "Fysioterapeutti",
    "physical_therapy_clinic": "Fysioterapia",
    "osteopath": "Osteopaatti",
    "massage_therapist": "Hieronta",
    "health": "Terveyspalvelu",
    "medical_clinic": "Terveydenhuolto"
}
# Googlen rajapintojen osoitteet (ei tarvitse muuttaa yleensä)
SEARCH_URL = "xxxx"
DETAILS_URL = "xxx"

# ======================
# APUTOIMINNOT
# ======================

def hae_sahkoposti(url):
    if not url:
        return ""
    try:
        response = requests.get(url, timeout=5)
        matches = re.findall(
            r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+",
            response.text
        )
        if matches:
            return matches[0]
    except:
        pass
    return ""

# ======================
# EXCEL tiedoston luonti
# ======================
#luodaan uusi excel-tiedosto 
wb = Workbook()
ws = wb.active
ws.title = "Yritykset"
#excelin otsikot
ws.append([
    "Yrityksen nimi",
    "Ammattiala",
    "Katuosoite",
    "Postinumero",
    "Paikkakunta",
    "Maa",
    "Puhelinnumero",
    "Sähköposti",
    "Nettisivu"
])
# Tänne tallennetaan jo käsitellyt yritykset, jotta sama yritys ei tule Exceliin moneen kertaan
kaytetyt_place_idt = set()

# ======================
# PÄÄLOGIIKKA - se varsinainen tiedonhaku
# ======================

for ammatti in AMMATTIALA_HAUT:
    for kaupunki in KAUPUNGIT:
        print(f"Haku käynnissä: {ammatti} / {kaupunki}")
        haku = f"{ammatti} {kaupunki}"
        
        # Haetaan lista yrityksistä Googlen Mapsista
        response = requests.get(SEARCH_URL, params={
            "query": haku,
            "key": API_KEY
        })

        data = response.json()

        for place in data.get("results", []):
            place_id = place.get("place_id")
            # Estetään duplikaatit
            if place_id in kaytetyt_place_idt:
                continue
            kaytetyt_place_idt.add(place_id)
            
            # Haetaan yrityksen tarkemmat tiedot
            details_response = requests.get(DETAILS_URL, params={
                "place_id": place_id,
                "fields": "formatted_phone_number,website,address_components,types",
                "key": API_KEY
            })

            details = details_response.json().get("result", {})

            # Ammattialan tunnistus
            types = details.get("types", [])
            ammattiala = ""
            #jos googel ei tunnista niin käytetään hakusanaa
            for t in types:
                if t in AMMATTIALA_MAP:
                    ammattiala = AMMATTIALA_MAP[t]
                    break

            if not ammattiala:
                ammattiala = ammatti.capitalize()

            # Osoitetiedot
            katu = ""
            paikkakunta = ""
            maa = ""

            for comp in details.get("address_components", []):
                if "route" in comp["types"]:
                    katu = comp["long_name"]
                if "street_number" in comp["types"]:
                    katu = comp["long_name"] + " " + katu
                if "locality" in comp["types"]:
                    paikkakunta = comp["long_name"]
                if "country" in comp["types"]:
                    maa = comp["long_name"]

            website = details.get("website", "")
            sahkoposti = hae_sahkoposti(website)
            
            #lisätään rivi exceliin
            ws.append([
                place.get("name", ""),
                ammattiala,
                katu,
                paikkakunta,
                maa,
                details.get("formatted_phone_number", ""),
                sahkoposti,
                website
            ])

            print(f"  Lisätty: {place.get('name', '')}")
            #hidastaa, jotta google ei estä pyyntöjä
            time.sleep(0.15)

# ======================
# TALLENNUS
# ======================

wb.save("yritykset.xlsx")
print("VALMIS! Kaikki ammattialat ja Varsinais-Suomi haettu.")
