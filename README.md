# Copilot Training Presentation

Interaktivní HTML prezentace ke školení **Microsoft Copilot pro úředníky**.

Projekt slouží jako vzdělávací materiál pro zaměstnance veřejné správy a vysvětluje:
- co je Microsoft Copilot,
- kde ho najít a jak ho používat,
- základy správného promptování,
- realistická očekávání od AI,
- příklady praktického využití v úřední praxi.

Prezentace je vytvořena jako **samostatná webová stránka (HTML)** bez závislosti na externích knihovnách.

---

## 🧭 Co v prezentaci najdete
- cca 20 slidů s tématy:
  - představení Copilota
  - agenda školení
  - dobré a špatné prompty (praktické příklady)
  - Copilot agenti
  - limity AI a bezpečné používání
- vizuálně oddělené sekce (karty, upozornění, příklady)
- jednoduchou navigaci vhodnou pro školení i prezentaci na projektoru

---

## ▶️ Jak prezentaci spustit

### Varianta 1 – lokálně (nejjednodušší)
1. Stáhni nebo naklonuj tento repozitář
2. Otevři soubor `index.html` v libovolném moderním webovém prohlížeči (Chrome, Edge, Safari)

Není potřeba žádná instalace ani server.

### Varianta 2 – online
Pokud je v repozitáři zapnuté GitHub Pages, lze prezentaci otevřít jako běžnou webovou stránku.

---

## ⌨️ Ovládání prezentace
- **← / →** – předchozí / další slide
- **Tlačítka dole** – klikací navigace
- Počítadlo v pravém horním rohu zobrazuje aktuální slide

---

## 🛠️ Jak prezentaci upravovat

### Úprava obsahu (texty)
1. Otevři soubor `index.html` v textovém editoru (VS Code, Notepad++, atd.)
2. Najdi příslušný slide pomocí komentářů (např. `<!-- Slide 5: Co Copilot nabízí -->`)
3. Uprav text uvnitř HTML tagů
4. Ulož soubor a obnov stránku v prohlížeči

### Úprava vzhledu (barvy, fonty, layout)
Všechny styly jsou umístěny v sekci `<style>` v hlavičce HTML dokumentu.

Můžeš upravit:
- **Barvy**: `.slide-title { color: #0078d4; }` – barva nadpisů
- **Fonty**: `font-family: 'Segoe UI', ...` – písmo
- **Rozložení**: změnou CSS tříd `.feature-grid`, `.comparison-box` atd.

### Přidání nového slidu
1. Zkopíruj existující slide blok (např. slide 2-19)
2. Vlož ho před uzavírací tag `</div>` kontejneru `.presentation-container`
3. Uprav obsah podle potřeby
4. Aktualizuj počet slidů v `<span id="totalSlides">20</span>` (nebo ponech, JavaScript to spočítá automaticky)

---

## 📋 Struktura projektu

```
copilot-training-presentation/
├── index.html                           # Hlavní prezentace
├── copilot-training-presentation-2.html # Alternativní verze
└── README.md                            # Tento soubor
```

---

## 🎨 Design a technologie

- **Čistý HTML5 + CSS3 + vanilla JavaScript** – žádné závislosti
- **Responzivní design** – funguje na různých velikostech obrazovek
- **Gradient pozadí** – moderní vzhled
- **Animace a hover efekty** – interaktivní prvky
- **Microsoft design language** – barvy a styl podle Microsoft brandingu

---

## 💡 Tipy pro prezentaci

1. **Spusť v režimu celé obrazovky (F11)** pro lepší zážitek
2. Používej **klávesové šipky** pro plynulé přecházení mezi slidy
3. Pro školení doporuč účastníkům otevřít si **copilot.microsoft.com** paralelně
4. Můžeš upravit **slide 20** a doplnit své kontaktní údaje

---

## 📄 Licence

Tento projekt je dostupný pro volné použití a úpravy pro vzdělávací účely ve veřejné správě.

---

## 🤝 Příspěvky

Máš nápad na vylepšení? Narazil/a jsi na chybu? Klidně:
- Otevři issue v repozitáři
- Pošli pull request s úpravou
- Sdílej vlastní příklady použití Copilota v úřední praxi

---

## 📞 Kontakt

Máš dotaz nebo zpětnou vazbu? Kontaktuj správce repozitáře.

---

**Vytvořeno s pomocí Microsoft Copilot a Claude AI** 🤖
