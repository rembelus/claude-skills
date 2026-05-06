# Eksport kart katalogowych PDF do Excel

Repozytorium zawiera skrypt Pythona do eksportu danych z kart katalogowych Tubes International z PDF do pliku Excel. Skrypt obsługuje strony z jedną kartą produktu oraz strony z dwiema kartami produktu, wykorzystując tabele techniczne jako punkty podziału strony.

## Instalacja

```powershell
py -m pip install -r requirements.txt
```

## Uruchomienie

```powershell
py tools/export_catalog_pdf_to_excel.py --pdf "D:\!!!Marketing\!Katalog_dane\Zbiorczy-PDF-15-11-2024_Część1.pdf"
```

Domyślnie wynik zostanie zapisany obok PDF jako:

```text
D:\!!!Marketing\!Katalog_dane\Zbiorczy-PDF-15-11-2024_Część1.xlsx
```

Możesz też wskazać własny plik wynikowy:

```powershell
py tools/export_catalog_pdf_to_excel.py `
  --pdf "D:\!!!Marketing\!Katalog_dane\Zbiorczy-PDF-15-11-2024_Część1.pdf" `
  --output "D:\!!!Marketing\!Katalog_dane\eksport_katalog.xlsx"
```

## Arkusze w pliku Excel

- `produkty` — jeden wiersz na produkt, z kolumnami odpowiadającymi schematowi A-F.
- `parametry` — parametry konstrukcyjne/materiałowe, np. materiał, wzmocnienie i temperatura pracy.
- `tabele_techniczne` — wszystkie wiersze tabel technicznych połączone z `product_id`.
- `debug_regiony` — współrzędne wykrytych obszarów produktu, pomocne przy korekcie ekstrakcji.
- `schemat` — mapowanie kolumn A-F z oznaczonego schematu.

Jeżeli po pierwszym eksporcie widzisz, że część strony została przypisana do złego produktu, najpierw sprawdź arkusz `debug_regiony`. W PDF-ach o innym układzie zwykle wystarczy dostroić marginesy `top - 220` i `bottom + 180` w funkcji `product_regions_for_page`.
