/**
 * =============================================================================
 * Puntikovy den - Drive to Slides Converter
 * =============================================================================
 *
 * Tento skript projde složky na Google Drive odkazované z hodnotícího
 * spreadsheet a vytvoří Google Slides prezentaci, kde každý obrázek = 1 slide.
 *
 * NASTAVENÍ:
 *   1. Otevřete spreadsheet 1_HODNOCENI_VZP_Vytvarná_aktivita
 *   2. Menu: Rozšíření > Apps Script
 *   3. Vložte tento kód
 *   4. Spusťte funkci createPresentationFromDrive()
 *
 * STRUKTURA SPREADSHEET (očekávaná):
 *   Sloupec A: Pořadí
 *   Sloupec B: číslo
 *   Sloupec C: Počet (VZP flag)
 *   Sloupec D: Odesílatel
 *   Sloupec E: Datum
 *   Sloupec F: Odkaz na přílohy (Google Drive folder URL)
 *   ...
 * =============================================================================
 */

// ==================== KONFIGURACE ====================

var CONFIG = {
  // Název výsledné prezentace
  PRESENTATION_NAME: "Puntikovy_den_2025_vytvarna_soutez",

  // Sheet s daty (název listu)
  SHEET_NAME: "1_HODNOCENI_Výtvarná_aktivita",

  // Sloupce (1-indexed)
  COL_PORADI: 1,       // A - Pořadí
  COL_ODESILATEL: 4,   // D - Odesílatel
  COL_ODKAZ: 6,        // F - Odkaz na přílohy

  // Řádek, kde začínají data (po hlavičce)
  DATA_START_ROW: 4,

  // Podporované formáty obrázků
  IMAGE_MIMETYPES: [
    "image/jpeg",
    "image/png",
    "image/gif",
    "image/bmp",
    "image/webp",
    "image/tiff"
  ],

  // Maximální šířka/výška obrázku na slidu (v bodech, slide = 720x405)
  SLIDE_WIDTH: 720,
  SLIDE_HEIGHT: 405,

  // Okraje pro obrázek (body)
  IMAGE_PADDING: 40,

  // Výška záhlaví (prostor pro název)
  HEADER_HEIGHT: 40,

  // Logování do spreadsheetu (sloupec pro poznámky)
  LOG_COL: 14  // Sloupec N - volitelný log
};

// ==================== HLAVNÍ FUNKCE ====================

/**
 * Hlavní funkce - vytvoří prezentaci ze všech složek.
 * Spusťte tuto funkci z Apps Script editoru.
 */
function createPresentationFromDrive() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();

  // Pokud chcete specifikovat sheet podle názvu:
  // var sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  var lastRow = sheet.getLastRow();

  Logger.log("Zahájení generování prezentace...");
  Logger.log("Počet řádků k zpracování: " + (lastRow - CONFIG.DATA_START_ROW + 1));

  // Vytvoř novou prezentaci
  var presentation = SlidesApp.create(CONFIG.PRESENTATION_NAME);

  // Smaž výchozí prázdný slide
  var slides = presentation.getSlides();
  if (slides.length > 0) {
    slides[0].remove();
  }

  // Vytvoř úvodní slide
  createTitleSlide_(presentation);

  var totalImages = 0;
  var totalFolders = 0;
  var errors = [];

  // Projdi všechny řádky
  for (var row = CONFIG.DATA_START_ROW; row <= lastRow; row++) {
    var poradi = sheet.getRange(row, CONFIG.COL_PORADI).getValue();
    var odesilatel = sheet.getRange(row, CONFIG.COL_ODESILATEL).getValue();
    var odkaz = sheet.getRange(row, CONFIG.COL_ODKAZ).getValue();

    // Přeskoč prázdné řádky
    if (!odkaz || odkaz === "") {
      continue;
    }

    // Vyčisti jméno odesílatele
    var senderName = cleanSenderName_(odesilatel);

    Logger.log("Zpracovávám: [" + poradi + "] " + senderName);

    try {
      var folderId = extractFolderId_(odkaz);

      if (!folderId) {
        errors.push("Řádek " + row + ": Nepodařilo se extrahovat ID složky z: " + odkaz);
        continue;
      }

      var folder = DriveApp.getFolderById(folderId);
      var images = getAllImagesFromFolder_(folder);

      Logger.log("  Nalezeno obrázků: " + images.length);

      // Vytvoř slide pro každý obrázek
      for (var i = 0; i < images.length; i++) {
        var slideTitle = senderName + "_" + (i + 1);

        try {
          addImageSlide_(presentation, images[i], slideTitle, poradi);
          totalImages++;
        } catch (imgError) {
          errors.push("Řádek " + row + ", obrázek " + (i + 1) + ": " + imgError.message);
          Logger.log("  CHYBA u obrázku " + (i + 1) + ": " + imgError.message);
        }
      }

      totalFolders++;

    } catch (e) {
      errors.push("Řádek " + row + " (" + senderName + "): " + e.message);
      Logger.log("  CHYBA: " + e.message);
    }
  }

  // Přidej závěrečný slide se statistikami
  createSummarySlide_(presentation, totalFolders, totalImages, errors);

  // Loguj výsledek
  var url = presentation.getUrl();
  Logger.log("===========================================");
  Logger.log("Prezentace vytvořena!");
  Logger.log("Složek zpracováno: " + totalFolders);
  Logger.log("Obrázků celkem: " + totalImages);
  Logger.log("Chyb: " + errors.length);
  Logger.log("URL: " + url);
  Logger.log("===========================================");

  // Zobraz dialog s výsledkem
  var ui = SpreadsheetApp.getUi();
  ui.alert(
    "Prezentace vytvořena!",
    "Zpracováno složek: " + totalFolders + "\n" +
    "Obrázků celkem: " + totalImages + "\n" +
    "Chyb: " + errors.length + "\n\n" +
    "Prezentaci najdete v Mém disku:\n" + url + "\n\n" +
    "Pro stažení jako .pptx: Soubor > Stáhnout > Microsoft PowerPoint (.pptx)",
    ui.ButtonSet.OK
  );
}

// ==================== POMOCNÉ FUNKCE ====================

/**
 * Vytvoří úvodní slide prezentace.
 */
function createTitleSlide_(presentation) {
  var slide = presentation.appendSlide(SlidesApp.PredefinedLayout.BLANK);

  // Pozadí
  slide.getBackground().setSolidFill("#1a237e");

  // Název
  var titleBox = slide.insertTextBox(
    "Puntíkový den 2025\nVýtvarná soutěž - hodnocení",
    CONFIG.SLIDE_WIDTH * 0.1,
    CONFIG.SLIDE_HEIGHT * 0.25,
    CONFIG.SLIDE_WIDTH * 0.8,
    CONFIG.SLIDE_HEIGHT * 0.4
  );
  var titleText = titleBox.getText();
  titleText.getTextStyle()
    .setFontSize(28)
    .setForegroundColor("#ffffff")
    .setBold(true)
    .setFontFamily("Arial");
  var titleParagraphs = titleText.getParagraphs();
  for (var p = 0; p < titleParagraphs.length; p++) {
    titleParagraphs[p].getRange().getParagraphStyle().setParagraphAlignment(SlidesApp.ParagraphAlignment.CENTER);
  }

  // Podnázev
  var subtitleBox = slide.insertTextBox(
    "K hodnocení přiřaďte 1-5 bodů (5 = nejlepší dílo)",
    CONFIG.SLIDE_WIDTH * 0.15,
    CONFIG.SLIDE_HEIGHT * 0.7,
    CONFIG.SLIDE_WIDTH * 0.7,
    CONFIG.SLIDE_HEIGHT * 0.15
  );
  var subText = subtitleBox.getText();
  subText.getTextStyle()
    .setFontSize(14)
    .setForegroundColor("#b3e5fc")
    .setFontFamily("Arial");
  var subParagraphs = subText.getParagraphs();
  for (var p = 0; p < subParagraphs.length; p++) {
    subParagraphs[p].getRange().getParagraphStyle().setParagraphAlignment(SlidesApp.ParagraphAlignment.CENTER);
  }
}

/**
 * Vytvoří závěrečný slide se souhrnem.
 */
function createSummarySlide_(presentation, totalFolders, totalImages, errors) {
  var slide = presentation.appendSlide(SlidesApp.PredefinedLayout.BLANK);
  slide.getBackground().setSolidFill("#1a237e");

  var summaryText = "Souhrn\n\n" +
    "Zpracovaných složek: " + totalFolders + "\n" +
    "Celkem obrázků/slidů: " + totalImages + "\n" +
    "Chyb při zpracování: " + errors.length;

  if (errors.length > 0) {
    summaryText += "\n\nChyby:\n" + errors.slice(0, 10).join("\n");
    if (errors.length > 10) {
      summaryText += "\n... a dalších " + (errors.length - 10) + " chyb (viz log)";
    }
  }

  var box = slide.insertTextBox(
    summaryText,
    CONFIG.SLIDE_WIDTH * 0.1,
    CONFIG.SLIDE_HEIGHT * 0.1,
    CONFIG.SLIDE_WIDTH * 0.8,
    CONFIG.SLIDE_HEIGHT * 0.8
  );
  var text = box.getText();
  text.getTextStyle()
    .setFontSize(14)
    .setForegroundColor("#ffffff")
    .setFontFamily("Arial");
}

/**
 * Přidá slide s jedním obrázkem.
 */
function addImageSlide_(presentation, imageFile, title, poradi) {
  var slide = presentation.appendSlide(SlidesApp.PredefinedLayout.BLANK);

  // Záhlaví s názvem
  var headerBox = slide.insertTextBox(
    "[" + poradi + "] " + title,
    10,
    5,
    CONFIG.SLIDE_WIDTH - 20,
    CONFIG.HEADER_HEIGHT - 10
  );
  var headerText = headerBox.getText();
  headerText.getTextStyle()
    .setFontSize(12)
    .setBold(true)
    .setForegroundColor("#1a237e")
    .setFontFamily("Arial");

  // Vložení obrázku
  var blob = imageFile.getBlob();
  var image = slide.insertImage(blob);

  // Získej rozměry obrázku
  var imgWidth = image.getWidth();
  var imgHeight = image.getHeight();

  // Dostupný prostor pro obrázek
  var availWidth = CONFIG.SLIDE_WIDTH - (2 * CONFIG.IMAGE_PADDING);
  var availHeight = CONFIG.SLIDE_HEIGHT - CONFIG.HEADER_HEIGHT - CONFIG.IMAGE_PADDING;

  // Spočítej škálování
  var scaleX = availWidth / imgWidth;
  var scaleY = availHeight / imgHeight;
  var scale = Math.min(scaleX, scaleY, 1); // Nezoom pokud je menší

  var newWidth = imgWidth * scale;
  var newHeight = imgHeight * scale;

  // Centruj obrázek
  var posX = (CONFIG.SLIDE_WIDTH - newWidth) / 2;
  var posY = CONFIG.HEADER_HEIGHT + (availHeight - newHeight) / 2;

  image.setWidth(newWidth);
  image.setHeight(newHeight);
  image.setLeft(posX);
  image.setTop(posY);

  // Název souboru ve spodní části
  var footerBox = slide.insertTextBox(
    imageFile.getName(),
    10,
    CONFIG.SLIDE_HEIGHT - 20,
    CONFIG.SLIDE_WIDTH - 20,
    15
  );
  var footerText = footerBox.getText();
  footerText.getTextStyle()
    .setFontSize(8)
    .setForegroundColor("#9e9e9e")
    .setFontFamily("Arial");
  var footerParagraphs = footerText.getParagraphs();
  for (var p = 0; p < footerParagraphs.length; p++) {
    footerParagraphs[p].getRange().getParagraphStyle().setParagraphAlignment(SlidesApp.ParagraphAlignment.RIGHT);
  }
}

/**
 * Rekurzivně získá všechny obrázky ze složky a podsložek.
 */
function getAllImagesFromFolder_(folder) {
  var images = [];

  // Získej obrázky z aktuální složky
  var files = folder.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    var mimeType = file.getMimeType();

    if (CONFIG.IMAGE_MIMETYPES.indexOf(mimeType) !== -1) {
      images.push(file);
    }
  }

  // Seřaď obrázky podle názvu
  images.sort(function(a, b) {
    return a.getName().localeCompare(b.getName());
  });

  // Rekurzivně projdi podsložky
  var subfolders = folder.getFolders();
  while (subfolders.hasNext()) {
    var subfolder = subfolders.next();
    var subImages = getAllImagesFromFolder_(subfolder);
    images = images.concat(subImages);
  }

  return images;
}

/**
 * Extrahuje ID složky z Google Drive URL.
 * Podporuje formáty:
 *   https://drive.google.com/drive/folders/FOLDER_ID
 *   https://drive.google.com/drive/folders/FOLDER_ID?usp=sharing
 *   a další varianty
 */
function extractFolderId_(url) {
  if (!url) return null;

  url = url.toString().trim();

  // Formát: /folders/ID
  var match = url.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  // Formát: id=ID
  match = url.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  // Pokud je to přímo ID (bez URL)
  if (/^[a-zA-Z0-9_-]{20,}$/.test(url)) {
    return url;
  }

  return null;
}

/**
 * Vyčistí jméno odesílatele z emailového formátu.
 * Např: '"Škola XY" <skola@email.cz>' -> 'Škola XY'
 *       '<email@test.cz>' -> 'email@test.cz'
 *       'jmeno@email.cz' -> 'jmeno@email.cz'
 */
function cleanSenderName_(sender) {
  if (!sender) return "Neznámý";

  sender = sender.toString().trim();

  // Pokus o extrakci jména z formátu "Jméno" <email>
  var nameMatch = sender.match(/^"?([^"<]+)"?\s*<[^>]+>$/);
  if (nameMatch) {
    return nameMatch[1].trim();
  }

  // Formát <email> - vrať email bez závorek
  var emailMatch = sender.match(/^<([^>]+)>$/);
  if (emailMatch) {
    return emailMatch[1];
  }

  // Jinak vrať jak je (oříznuté)
  return sender.replace(/[<>"]/g, "").trim() || "Neznámý";
}

// ==================== MENU ====================

/**
 * Přidá vlastní menu do spreadsheetu při otevření.
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu("Puntíkový den")
    .addItem("Vytvořit prezentaci z obrázků", "createPresentationFromDrive")
    .addItem("Test - zpracovat jen první řádek", "testFirstRow")
    .addSeparator()
    .addItem("Nápověda", "showHelp")
    .addToUi();
}

/**
 * Testovací funkce - zpracuje jen první řádek.
 */
function testFirstRow() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  var row = CONFIG.DATA_START_ROW;

  var poradi = sheet.getRange(row, CONFIG.COL_PORADI).getValue();
  var odesilatel = sheet.getRange(row, CONFIG.COL_ODESILATEL).getValue();
  var odkaz = sheet.getRange(row, CONFIG.COL_ODKAZ).getValue();

  var senderName = cleanSenderName_(odesilatel);

  Logger.log("Test - Pořadí: " + poradi);
  Logger.log("Test - Odesílatel: " + odesilatel + " -> " + senderName);
  Logger.log("Test - Odkaz: " + odkaz);

  var folderId = extractFolderId_(odkaz);
  Logger.log("Test - Folder ID: " + folderId);

  if (folderId) {
    var folder = DriveApp.getFolderById(folderId);
    var images = getAllImagesFromFolder_(folder);
    Logger.log("Test - Nalezeno obrázků: " + images.length);

    for (var i = 0; i < images.length; i++) {
      Logger.log("  " + images[i].getName() + " (" + images[i].getMimeType() + ")");
    }

    // Vytvoř testovací prezentaci
    var presentation = SlidesApp.create("TEST_" + CONFIG.PRESENTATION_NAME);
    presentation.getSlides()[0].remove();

    for (var i = 0; i < images.length; i++) {
      var slideTitle = senderName + "_" + (i + 1);
      addImageSlide_(presentation, images[i], slideTitle, poradi);
    }

    var ui = SpreadsheetApp.getUi();
    ui.alert(
      "Test dokončen",
      "Odesílatel: " + senderName + "\n" +
      "Obrázků: " + images.length + "\n\n" +
      "Testovací prezentace: " + presentation.getUrl(),
      ui.ButtonSet.OK
    );
  }
}

/**
 * Zobrazí nápovědu.
 */
function showHelp() {
  var ui = SpreadsheetApp.getUi();
  ui.alert(
    "Nápověda - Puntíkový den",
    "Tento skript vytvoří Google Slides prezentaci z obrázků uložených " +
    "ve složkách na Google Drive.\n\n" +
    "POSTUP:\n" +
    "1. Klikněte na 'Puntíkový den > Vytvořit prezentaci z obrázků'\n" +
    "2. Počkejte na dokončení (může trvat několik minut)\n" +
    "3. Prezentaci najdete v 'Můj disk' na Google Drive\n" +
    "4. Pro .pptx: Otevřete prezentaci > Soubor > Stáhnout > PowerPoint\n\n" +
    "TIP: Použijte nejprve 'Test - zpracovat jen první řádek' " +
    "pro ověření, že vše funguje správně.\n\n" +
    "KONFIGURACE:\n" +
    "Pokud se sloupce v tabulce liší, upravte sekci CONFIG v kódu skriptu.",
    ui.ButtonSet.OK
  );
}
