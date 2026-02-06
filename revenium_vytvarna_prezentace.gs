/**
 * =============================================================================
 * Revenium - Vytvarna aktivita - Drive to Slides Converter (DAVKOVE ZPRACOVANI)
 * =============================================================================
 *
 * Skript projde slozky na Google Drive a vytvori prezentaci
 * pro hodnoceni del 118 - 156 z tabulky "1_HODNOCENI_Revenium_Vytvarna_aktivita".
 * Kazdy obrazek = 1 slide. Pouziva davkove zpracovani kvuli
 * 6minutovemu limitu Google Apps Script.
 *
 * POUZITI:
 *   Menu: Revenium hodnoceni > Spustit / Pokracovat
 *   Spoustejte opakovane, dokud se nezobrazi "HOTOVO".
 *
 * STRUKTURA SPREADSHEET:
 *   Sloupec A: Poradi (1-39)
 *   Sloupec B: Pocet - cislo dila (118-156)
 *   Sloupec C: Hodnoti
 *   Sloupec D: Odesilatel
 *   Sloupec E: Datum
 *   Sloupec F: Odkaz na prilohy (Google Drive folder URL)
 *   Sloupec G: Soucet bodu
 *   Data zacinaji na radku 4.
 * =============================================================================
 */

// ==================== KONFIGURACE ====================

var CONFIG = {
  PRESENTATION_NAME: "Revenium_Vytvarna_aktivita_2025_hodnoceni",
  COL_PORADI: 1,       // A - poradi v tabulce
  COL_POCET: 2,        // B - cislo dila (118-156)
  COL_HODNOTI: 3,      // C - hodnoti
  COL_ODESILATEL: 4,   // D - odesilatel
  COL_DATUM: 5,        // E - datum
  COL_ODKAZ: 6,        // F - odkaz na prilohy
  COL_SOUCET: 7,       // G - soucet bodu
  DATA_START_ROW: 4,
  IMAGE_MIMETYPES: [
    "image/jpeg", "image/png", "image/gif",
    "image/bmp", "image/webp", "image/tiff"
  ],
  SLIDE_WIDTH: 720,
  SLIDE_HEIGHT: 405,
  IMAGE_PADDING: 40,
  HEADER_HEIGHT: 40,
  // Casovy limit v ms - zastavit po 5 minutach (limit je 6 min)
  TIME_LIMIT_MS: 5 * 60 * 1000
};

// ==================== HLAVNI FUNKCE ====================

/**
 * Spusti nebo pokracuje v generovani prezentace.
 * Spoustejte opakovane, dokud neni hotovo.
 */
function createPresentationFromDrive() {
  var startTime = new Date().getTime();
  var props = PropertiesService.getScriptProperties();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  var lastRow = sheet.getLastRow();

  // Nacti ulozeny stav nebo zacni od zacatku
  var state = loadState_(props);
  var presentation;
  var isResume = false;

  if (state.presentationId) {
    // Pokracujeme v existujici prezentaci
    try {
      presentation = SlidesApp.openById(state.presentationId);
      isResume = true;
      Logger.log("Pokracuji od radku " + state.currentRow +
        " (zpracovano slozek: " + state.totalFolders +
        ", obrazku: " + state.totalImages + ")");
    } catch (e) {
      // Prezentace neexistuje, zacneme znovu
      Logger.log("Prezentace nenalezena, zacinam znovu.");
      state = resetState_();
    }
  }

  if (!isResume) {
    // Nova prezentace
    presentation = SlidesApp.create(CONFIG.PRESENTATION_NAME);
    var slides = presentation.getSlides();
    if (slides.length > 0) {
      slides[0].remove();
    }
    createTitleSlide_(presentation);
    state.presentationId = presentation.getId();
    state.currentRow = CONFIG.DATA_START_ROW;
    state.totalFolders = 0;
    state.totalImages = 0;
    state.errors = [];
    saveState_(props, state);
    Logger.log("Nova prezentace vytvorena: " + presentation.getUrl());
  }

  // Zpracovavej radky od mista, kde jsme skoncili
  var row = state.currentRow;
  var stoppedEarly = false;

  for (; row <= lastRow; row++) {
    // Kontrola casu - zastavit pred limitem
    var elapsed = new Date().getTime() - startTime;
    if (elapsed > CONFIG.TIME_LIMIT_MS) {
      Logger.log("Casovy limit - zastavuji na radku " + row);
      stoppedEarly = true;
      break;
    }

    var poradi = sheet.getRange(row, CONFIG.COL_PORADI).getValue();
    var cisloDila = sheet.getRange(row, CONFIG.COL_POCET).getValue();
    var odesilatel = sheet.getRange(row, CONFIG.COL_ODESILATEL).getValue();
    var odkaz = sheet.getRange(row, CONFIG.COL_ODKAZ).getValue();

    if (!odkaz || odkaz === "") {
      continue;
    }

    var senderName = cleanSenderName_(odesilatel);
    Logger.log("Zpracovavam: dilo c. " + cisloDila + " [" + poradi + "] " + senderName);

    try {
      var folderId = extractFolderId_(odkaz);

      if (!folderId) {
        state.errors.push("Radek " + row + " (dilo " + cisloDila + "): Neplatny odkaz");
        continue;
      }

      var folder = DriveApp.getFolderById(folderId);
      var images = getAllImagesFromFolder_(folder);

      Logger.log("  Nalezeno obrazku: " + images.length);

      for (var i = 0; i < images.length; i++) {
        // Kontrola casu i uvnitr slozky
        elapsed = new Date().getTime() - startTime;
        if (elapsed > CONFIG.TIME_LIMIT_MS) {
          Logger.log("Casovy limit uprostred slozky - radek " + row);
          stoppedEarly = true;
          break;
        }

        var slideTitle = senderName + "_" + (i + 1);
        try {
          addImageSlide_(presentation, images[i], slideTitle, cisloDila);
          state.totalImages++;
        } catch (imgError) {
          state.errors.push("Radek " + row + " (dilo " + cisloDila + "), obr " + (i + 1) + ": " + imgError.message);
          Logger.log("  CHYBA: " + imgError.message);
        }
      }

      if (stoppedEarly) break;
      state.totalFolders++;

    } catch (e) {
      state.errors.push("Radek " + row + " (dilo " + cisloDila + ", " + senderName + "): " + e.message);
      Logger.log("  CHYBA: " + e.message);
    }
  }

  if (stoppedEarly) {
    // Uloz stav a informuj uzivatele
    state.currentRow = row;
    saveState_(props, state);

    var ui = SpreadsheetApp.getUi();
    ui.alert(
      "Davka dokoncena - spustte znovu",
      "Zpracovano zatim:\n" +
      "  Slozek: " + state.totalFolders + "\n" +
      "  Obrazku: " + state.totalImages + "\n" +
      "  Aktualni radek: " + row + " z " + lastRow + "\n\n" +
      "Kliknete znovu na:\n" +
      "Revenium hodnoceni > Spustit / Pokracovat\n\n" +
      "Opakujte, dokud se nezobrazi HOTOVO.",
      ui.ButtonSet.OK
    );
  } else {
    // Vsechno hotovo
    createSummarySlide_(presentation, state.totalFolders, state.totalImages, state.errors);
    var url = presentation.getUrl();

    // Vymaz ulozeny stav
    clearState_(props);

    Logger.log("=== HOTOVO ===");
    Logger.log("Slozek: " + state.totalFolders);
    Logger.log("Obrazku: " + state.totalImages);
    Logger.log("Chyb: " + state.errors.length);
    Logger.log("URL: " + url);

    var ui = SpreadsheetApp.getUi();
    ui.alert(
      "HOTOVO - Prezentace dokoncena!",
      "Zpracovano slozek: " + state.totalFolders + "\n" +
      "Obrazku celkem: " + state.totalImages + "\n" +
      "Chyb: " + state.errors.length + "\n\n" +
      "Prezentace: " + url + "\n\n" +
      "Dila 118-156 zpracovana.\n\n" +
      "Pro stazeni jako .pptx:\n" +
      "Otevrete prezentaci > Soubor > Stahnout > Microsoft PowerPoint (.pptx)",
      ui.ButtonSet.OK
    );
  }
}

/**
 * Resetuje stav - smaze ulozeny prubeh a zacne od zacatku.
 */
function resetProgress() {
  var props = PropertiesService.getScriptProperties();
  clearState_(props);
  var ui = SpreadsheetApp.getUi();
  ui.alert("Stav resetovan", "Priste se zacne od zacatku s novou prezentaci.", ui.ButtonSet.OK);
}

// ==================== STAV (UKLADANI PRUBEHU) ====================

function loadState_(props) {
  var saved = props.getProperty("BATCH_STATE");
  if (saved) {
    try {
      return JSON.parse(saved);
    } catch (e) {
      return resetState_();
    }
  }
  return resetState_();
}

function resetState_() {
  return {
    presentationId: null,
    currentRow: CONFIG.DATA_START_ROW,
    totalFolders: 0,
    totalImages: 0,
    errors: []
  };
}

function saveState_(props, state) {
  // Omez velikost errors aby se vesly do Properties (limit 9KB)
  var toSave = {
    presentationId: state.presentationId,
    currentRow: state.currentRow,
    totalFolders: state.totalFolders,
    totalImages: state.totalImages,
    errors: state.errors.slice(0, 50)
  };
  props.setProperty("BATCH_STATE", JSON.stringify(toSave));
}

function clearState_(props) {
  props.deleteProperty("BATCH_STATE");
}

// ==================== POMOCNE FUNKCE ====================

function createTitleSlide_(presentation) {
  var slide = presentation.appendSlide(SlidesApp.PredefinedLayout.BLANK);
  slide.getBackground().setSolidFill("#1a237e");

  var titleBox = slide.insertTextBox(
    "Revenium 2025\nVytvarna aktivita - hodnoceni del 118-156",
    CONFIG.SLIDE_WIDTH * 0.1,
    CONFIG.SLIDE_HEIGHT * 0.25,
    CONFIG.SLIDE_WIDTH * 0.8,
    CONFIG.SLIDE_HEIGHT * 0.4
  );
  titleBox.getText().getTextStyle()
    .setFontSize(28)
    .setForegroundColor("#ffffff")
    .setBold(true)
    .setFontFamily("Arial");

  var subtitleBox = slide.insertTextBox(
    "K peti z pridelenych del priradte 1-5 bodu\n5 = nejlepsi dilo, 4 = druhe nejlepsi dilo atd.",
    CONFIG.SLIDE_WIDTH * 0.15,
    CONFIG.SLIDE_HEIGHT * 0.7,
    CONFIG.SLIDE_WIDTH * 0.7,
    CONFIG.SLIDE_HEIGHT * 0.2
  );
  subtitleBox.getText().getTextStyle()
    .setFontSize(14)
    .setForegroundColor("#b3e5fc")
    .setFontFamily("Arial");
}

function createSummarySlide_(presentation, totalFolders, totalImages, errors) {
  var slide = presentation.appendSlide(SlidesApp.PredefinedLayout.BLANK);
  slide.getBackground().setSolidFill("#1a237e");

  var summaryText = "Souhrn\n\n" +
    "Zpracovanych slozek: " + totalFolders + "\n" +
    "Celkem obrazku/slidu: " + totalImages + "\n" +
    "Chyb pri zpracovani: " + errors.length;

  if (errors.length > 0) {
    summaryText += "\n\nChyby:\n" + errors.slice(0, 10).join("\n");
    if (errors.length > 10) {
      summaryText += "\n... a dalsich " + (errors.length - 10) + " chyb";
    }
  }

  var box = slide.insertTextBox(
    summaryText,
    CONFIG.SLIDE_WIDTH * 0.1,
    CONFIG.SLIDE_HEIGHT * 0.1,
    CONFIG.SLIDE_WIDTH * 0.8,
    CONFIG.SLIDE_HEIGHT * 0.8
  );
  box.getText().getTextStyle()
    .setFontSize(14)
    .setForegroundColor("#ffffff")
    .setFontFamily("Arial");
}

/**
 * Prida slide s obrazkem.
 * V zahlavi pouziva cislo dila (118-156) z sloupce B.
 */
function addImageSlide_(presentation, imageFile, title, cisloDila) {
  var slide = presentation.appendSlide(SlidesApp.PredefinedLayout.BLANK);

  var headerBox = slide.insertTextBox(
    "Dilo c. " + cisloDila + " | " + title,
    10, 5,
    CONFIG.SLIDE_WIDTH - 20,
    CONFIG.HEADER_HEIGHT - 10
  );
  headerBox.getText().getTextStyle()
    .setFontSize(12)
    .setBold(true)
    .setForegroundColor("#1a237e")
    .setFontFamily("Arial");

  var blob = imageFile.getBlob();
  var image = slide.insertImage(blob);

  var imgWidth = image.getWidth();
  var imgHeight = image.getHeight();
  var availWidth = CONFIG.SLIDE_WIDTH - (2 * CONFIG.IMAGE_PADDING);
  var availHeight = CONFIG.SLIDE_HEIGHT - CONFIG.HEADER_HEIGHT - CONFIG.IMAGE_PADDING;
  var scale = Math.min(availWidth / imgWidth, availHeight / imgHeight, 1);

  var newWidth = imgWidth * scale;
  var newHeight = imgHeight * scale;
  image.setWidth(newWidth);
  image.setHeight(newHeight);
  image.setLeft((CONFIG.SLIDE_WIDTH - newWidth) / 2);
  image.setTop(CONFIG.HEADER_HEIGHT + (availHeight - newHeight) / 2);

  var footerBox = slide.insertTextBox(
    imageFile.getName(),
    10, CONFIG.SLIDE_HEIGHT - 20,
    CONFIG.SLIDE_WIDTH - 20, 15
  );
  footerBox.getText().getTextStyle()
    .setFontSize(8)
    .setForegroundColor("#9e9e9e")
    .setFontFamily("Arial");
}

function getAllImagesFromFolder_(folder) {
  var images = [];

  var files = folder.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    if (CONFIG.IMAGE_MIMETYPES.indexOf(file.getMimeType()) !== -1) {
      images.push(file);
    }
  }

  images.sort(function(a, b) {
    return a.getName().localeCompare(b.getName());
  });

  var subfolders = folder.getFolders();
  while (subfolders.hasNext()) {
    var subImages = getAllImagesFromFolder_(subfolders.next());
    images = images.concat(subImages);
  }

  return images;
}

function extractFolderId_(url) {
  if (!url) return null;
  url = url.toString().trim();

  var match = url.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  match = url.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  if (/^[a-zA-Z0-9_-]{20,}$/.test(url)) return url;

  return null;
}

function cleanSenderName_(sender) {
  if (!sender) return "Neznamy";
  sender = sender.toString().trim();

  var nameMatch = sender.match(/^"?([^"<]+)"?\s*<[^>]+>$/);
  if (nameMatch) return nameMatch[1].trim();

  var emailMatch = sender.match(/^<([^>]+)>$/);
  if (emailMatch) return emailMatch[1];

  // Pokud je to jen email bez <>
  var pureEmail = sender.match(/^[^\s@]+@[^\s@]+\.[^\s@]+$/);
  if (pureEmail) return sender;

  return sender.replace(/[<>"]/g, "").trim() || "Neznamy";
}

// ==================== MENU ====================

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Revenium hodnoceni")
    .addItem("Spustit / Pokracovat", "createPresentationFromDrive")
    .addItem("Reset - zacat znovu", "resetProgress")
    .addSeparator()
    .addItem("Napoveda", "showHelp")
    .addToUi();
}

function showHelp() {
  SpreadsheetApp.getUi().alert(
    "Napoveda - Revenium vytvarna aktivita",
    "Tento skript vytvori prezentaci z obrazku na Google Drive\n" +
    "pro hodnoceni del 118-156.\n\n" +
    "POSTUP:\n" +
    "1. Kliknete: Revenium hodnoceni > Spustit / Pokracovat\n" +
    "2. Po dokonceni davky kliknete ZNOVU na Spustit / Pokracovat\n" +
    "3. Opakujte, dokud se nezobrazi HOTOVO\n" +
    "4. Prezentaci stahnete jako .pptx: Soubor > Stahnout > PowerPoint\n\n" +
    "HODNOCENI:\n" +
    "K peti z pridelenych del priradte 1-5 bodu\n" +
    "5 = nejlepsi dilo, 4 = druhe nejlepsi dilo atd.\n" +
    "Kriterium hodnoceni je ciste subjektivni pocit z dila\n" +
    "(nekde jsou jen fotografie, nekde i videa).\n\n" +
    "RESET:\n" +
    "Pokud chcete zacat znovu: Revenium hodnoceni > Reset - zacat znovu",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}
