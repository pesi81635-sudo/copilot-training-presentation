# Puntikovy den - Drive to Slides: Navod k pouziti

## Co skript dela

Skript automaticky projde vsechny slozky na Google Drive (odkazovane z hodnoticiho spreadsheet), stahne z nich obrazky a vytvori Google Slides prezentaci, kde:

- **Kazdy obrazek = 1 slide**
- **Kazdy slide je pojmenovan**: `[poradi] JmenoOdesilatele_1`, `[poradi] JmenoOdesilatele_2` atd.
- Rekurzivne prochazi i podslozky
- Podporuje JPG, PNG, GIF, BMP, WebP, TIFF

---

## Postup instalace (5 minut)

### 1. Otevrete spreadsheet

Otevrete `1_HODNOCENI_VZP_Vytvarna_aktivita` v Google Sheets.

### 2. Otevrete Apps Script editor

Menu: **Rozsireni** > **Apps Script**

### 3. Vlozte kod

1. V Apps Script editoru smazte vychozi obsah souboru `Code.gs`
2. Zkopirujte cely obsah souboru `drive-to-slides.gs` a vlozte ho
3. Kliknete na ikonu diskety (Ulozit) nebo Ctrl+S

### 4. Overeni nastaveni

Zkontrolujte sekci `CONFIG` na zacatku skriptu. Dulezite jsou:

| Parametr | Aktualni hodnota | Popis |
|----------|-----------------|-------|
| `COL_PORADI` | 1 (sloupec A) | Sloupec s poradim |
| `COL_ODESILATEL` | 4 (sloupec D) | Sloupec s odesilatelem |
| `COL_ODKAZ` | 6 (sloupec F) | Sloupec s odkazem na Drive slozku |
| `DATA_START_ROW` | 4 | Cislo radku, kde zacinaji data |

Pokud se vase tabulka lisi, upravte hodnoty.

### 5. Autorizace

Pri prvnim spusteni Google pozada o povoleni pristupu k Drive a Slides. Kliknete na:
1. **Zkontrolovat opravneni**
2. **Vyberte svuj ucet**
3. **Pokrocile** > **Prejit na [nazev projektu]**
4. **Povolit**

---

## Pouziti

### Testovaci beh (doporuceno nejdrive)

1. Vrazte se do spreadsheet
2. Menu: **Puntikovy den** > **Test - zpracovat jen prvni radek**
3. Overite, ze se vytvorila testovaci prezentace s obrazky z prvni slozky

### Plne spusteni

1. Menu: **Puntikovy den** > **Vytvorit prezentaci z obrazku**
2. Pockejte na dokonceni (cca 1-5 minut podle poctu obrazku)
3. Zobrazi se dialog s vysledkem a odkazem na prezentaci

### Stazeni jako PowerPoint (.pptx)

1. Otevrete vytvorenou prezentaci v Google Slides
2. Menu: **Soubor** > **Stahnout** > **Microsoft PowerPoint (.pptx)**
3. Soubor .pptx predejte hodnotiteli

---

## Struktura vystupu

```
Prezentace:
  [Slide 1] Uvodni slide - nazev souteze
  [Slide 2] [40] gabriela.pecenkova_1
  [Slide 3] [40] gabriela.pecenkova_2
  ...
  [Slide N] [41] bachmacska710berusky_1
  [Slide N+1] [41] bachmacska710berusky_2
  ...
  [Posledni] Shrnuti - statistiky zpracovani
```

---

## Reseni problemu

### "Nemam pristup ke slozce"
- Uistete se, ze mate pristup ke vsem sdilenym slozkam na Drive
- Slozky musi byt sdilene s vasim Google uctem

### "Skript bezi moc dlouho"
- Google Apps Script ma limit 6 minut
- Pokud mate vice nez ~200 obrazku, skript muze prekrocit limit
- Reseni: Rozdelete spreadsheet na mensi casti a spustte po castech

### "Menu Puntikovy den se nezobrazuje"
- Zavrte a znovu otevrete spreadsheet
- Nebo spustte funkci `onOpen()` rucne z Apps Script editoru

### Skript hlasi chyby u nekterych slozek
- Zkontrolujte, ze URL v sloupci F jsou platne odkazy na Google Drive slozky
- Nektere slozky mohou obsahovat jen videa (ty se preskoci - skript zpracovava jen obrazky)

---

## Omezeni

- **Videa nejsou zahrnuta** - skript zpracovava pouze obrazkove soubory
- **Casovy limit 6 minut** - pro velmi velke objemy dat muze byt treba rozdelit na casti
- **Velikost prezentace** - Google Slides ma limit cca 100 MB na prezentaci
