# XTB Tax Consolidation Script (PIT-38)

Skrypt napisanany w Pythonie, który automatyzuje proces konsolidacji raportów z platformy XTB (subkonta PLN, USD, EUR) na potrzeby poprawnego wypełnienia deklaracji podatkowej PIT-38.

## Główne Funkcje

* **Konsolidacja wielu kont**: Przetwarza jednocześnie wiele plików `.xlsx` dla różnych walut (PLN, USD, EUR).
* **Pobieranie kursów NBP**: Dla każdej transakcji automatycznie pobiera średni kurs NBP z dnia roboczego poprzedzającego transakcję (zgodnie z art. 11a ustawy o PIT).
* **Analiza Portfela (ROI)**: Wylicza realną stopę zwrotu (Return on Investment) dla każdego subkonta z osobna oraz dla całego portfela zbiorczo.
* **Weryfikacja e-PIT**: Porównuje faktyczne wyniki wyliczone metodą NBP z uproszczonymi wartościami z informacji PIT-8C wystawianej przez brokera, wskazując ewentualne różnice.
* **Instrukcja PIT-38**: Generuje gotowe liczby do wpisania w konkretne rubryki formularza:
    * **Sekcja C**: Poz. 22 i 23 (Inne przychody i koszty wynikające z kont walutowych i różnic kursowych).
    * **Sekcja G**: Poz. 47 i 48 (Zryczałtowany podatek od dywidend zagranicznych i kwota podatku zapłaconego za granicą).

## Logika Działania

Skrypt rygorystycznie podchodzi do kwestii dywidend zagranicznych:
1. **Filtrowanie**: Automatycznie odrzuca polskie spółki (już opodatkowane u źródła przez XTB), skupiając się wyłącznie na dochodach zagranicznych.
2. **Kompensacja**: Wylicza limit kredytu podatkowego (zazwyczaj 15% zgodnie z umowami o unikaniu podwójnego opodatkowania) i zestawia go z polską stawką 19%.
3. **Zaokrąglenia**: Sumuje wszystkie "małe wartości" (np. dywidendy po kilka centów) przed końcowym zaokrągleniem, co zapewnia maksymalną precyzję i zgodność z ordynacją podatkową.

