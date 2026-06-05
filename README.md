# XPLUS FIT-O-FOLIO — MVP-app

**Slogan:** Mijn fysieke groei in beeld

Deze Streamlit-app verwerkt Sportkompas-testresultaten tot een FIT-O-FOLIO Bewegingsprofiel.

## Wat werkt in deze MVP?

- Upload Excelbestand met Sportkompas-testresultaten
- Upload normtabellen jongens en meisjes als PDF
- Automatische leeftijdsbepaling
- Vlaams normpercentiel via interpolatie
- Schoolpercentiel per leeftijd en geslacht
- KLUSCE-domeinscores:
  - Kracht
  - Lenigheid
  - Uithouding
  - Snelheid
  - Coördinatie
  - Evenwicht
- Bewegingsindex
- Sterktes en groeikansen
- SportDNA-preview
- Excel-export
- Wordrapport per leerling
- ZIP met leerlingrapporten
- Word-klasoverzicht

## Lokaal starten

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Online via Streamlit Cloud

1. Maak een GitHub repository.
2. Upload `app.py` en `requirements.txt`.
3. Ga naar Streamlit Community Cloud.
4. Kies je repository.
5. Start de app.

## Verwachte kolommen in Excel

De app probeert kolomnamen slim te herkennen. Deze namen werken zeker:

- Voornaam
- Naam
- Klas
- Geslacht
- Geboortedatum
- Testdatum
- Schooljaar
- Staande vertesprong (cm)
- Knie push-ups
- Zittend reiken (cm)
- Endurance shuttle run (min)
- Zijwaarts springen
- Oog-hand coördinatie
- Dynamisch evenwicht

## Belangrijk

Dit is een MVP: bruikbaar als eerste werkende versie, maar nog geen volledig afgewerkte productie-app met login, databank en GDPR-beheer.
