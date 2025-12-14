function checkEditAndCreateDraft(e) {
  // ... (Diese Funktion bleibt unverändert) ...
  Logger.log("--- TRIGGER GESTARTET ---");
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const editedRow = e.range.getRow();

  if (sheet.getName() !== SHEET_NAME || editedRow === 1) {
    Logger.log("Bedingung nicht erfüllt (falsches Blatt oder Kopfzeile). Skript wird beendet.");
    return;
  }
  
  const art = sheet.getRange(editedRow, 2).getValue();
  if (art.toString().toLowerCase().includes("bestellung")) {
    Logger.log("Bedingung 'Bestellung' erfüllt. Starte Verarbeitung...");
    processOrderFromRow(sheet, editedRow);
  } else {
    Logger.log("Bedingung 'Bestellung' nicht erfüllt. Skript wird beendet.");
  }
  Logger.log("--- TRIGGER BEENDET ---");
}

function processOrderFromRow(sheet, rowNumber) {
  try {
    Logger.log(`--- Verarbeite Bestellung aus Zeile ${rowNumber} ---`);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const rowData = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    let orderItems = [];
    for (let i = 2; i < headers.length; i++) {
      if (rowData[i] !== "" && rowData[i] !== null && headers[i] !== 'Anmerkung') {
        // Einfaches Mapping anstelle einer Zuordnungstabelle
        const artikel = mapArtikel(headers[i]);
        if (artikel) {
          orderItems.push({ menge: rowData[i], artikel: artikel });
        }
      }
    }
    const anmerkungRoh = rowData[headers.indexOf('Anmerkung')];

    // Ersetze KI-Aufruf durch lokalen Table-Builder
    const orderTableHtml = buildOrderTableHtml(orderItems);
    Logger.log("HTML-Tabelle erstellt.");

    // 2. KI-Aufruf: Anmerkungen umformulieren (nur wenn vorhanden)
    let anmerkungHtml = "";
    if (anmerkungRoh) {
      Logger.log("Formuliere Anmerkungen um...");
      const anmerkungProfi = rewriteNote(anmerkungRoh);
      anmerkungHtml = `<p><b>Zusätzliche Anmerkungen:</b><br>${anmerkungProfi}</p>`;
      Logger.log("Professionelle Anmerkung erhalten.");
    }
    
    // 3. Komplette E-Mail zusammensetzen
    const finalEmailHtml = `
      <p>Sehr geehrte Damen und Herren,</p>
      <p>anbei meine Bestellung:</p>
      ${orderTableHtml}
      ${anmerkungHtml}
      <p>Mit freundlichen Grüßen,<br>Simon Stiegler</p>
    `;

    // 4. Label prüfen und Draft erstellen
    let label = GmailApp.getUserLabelByName(LABEL_NAME);
    if (!label) {
      label = GmailApp.createLabel(LABEL_NAME);
    }
    
    const draft = GmailApp.createDraft(
      EMAIL_RECIPIENT,
      EMAIL_SUBJECT,
      "", 
      { htmlBody: finalEmailHtml }
    );
    //draft.getMessage().addLabel(label);
    Logger.log(`ERFOLG: Gmail-Entwurf wurde erstellt.`);
    
  } catch (err) {
    Logger.log("!!! FEHLER in processOrderFromRow: " + err.toString());
  }
}

// ====================================================================
// GEMINI API-FUNKTIONEN
// ====================================================================

function callGemini(prompt) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-lite:generateContent?key=${GEMINI_API_KEY}`;
  const payload = { "contents": [{ "parts": [{ "text": prompt }] }] };
  const options = { 'method': 'post', 'contentType': 'application/json', 'payload': JSON.stringify(payload) };

  try {
    const response = UrlFetchApp.fetch(url, options);
    const responseData = JSON.parse(response.getContentText());
    return responseData.candidates[0].content.parts[0].text;
  } catch (err) {
    Logger.log("!!! FEHLER bei der Kommunikation mit der Gemini API: " + err.toString());
    return `Fehler bei der API-Kommunikation: ${err.message}`;
  }
}

// Neue Funktion nur für die Anmerkungen
function rewriteNote(note) {
  const prompt = `
    Formuliere die folgende Anmerkung professionell und höflich in einem kurzen Satz um.
    Gib NUR den umformulierten Satz zurück.
    
    **URSPRÜNGLICHE ANMERKUNG:**
    "${note}"
  `;
  return callGemini(prompt);
}

// Neue Funktion für das Mapping
function mapArtikel(header) {
  const mapping = {
    "Helles": "Hofmann Helles 0,5 L",
    "Pils": "Hofmann Pils 0,333 L",
    "Silber": "Franken Brunnen Silber 0,5 L",
    "Radler": "Hofmann Radler 0,5 L",
    "Weizen": "Hofmann Weizen 0,5 L",
    "Cola 0,5": "Cola 0,5 L",
    "Cola 1": "Cola 1,0 L",
    "Wasser blau": "Franken Brunnen Wasser spritzig",
    "Wasser grün": "Franken Brunnen Wasser medium",
    "Raspa": "Franken Brunnen Raspa 0,5 L",
    "Iso": "Iso Sport",
    "Tee-ole": "Franken Brunnen Tee ole",
    "Spezi": "Franken Brunnen Spezi 0,5 L",
    // ... weitere Zuordnungen ...
  };
  return mapping[header] || null; // Gibt null zurück, wenn kein Mapping vorhanden ist
}

// Neuer Helper: baut eine einfache HTML-Tabelle aus den Items
function buildOrderTableHtml(items) {
  if (!items || items.length === 0) return '<p><i>Keine Artikel bestellt.</i></p>';
  const rows = items.map(it => `<tr><td>${escapeHtml(it.menge)}</td><td>${escapeHtml(it.artikel)}</td></tr>`).join('');
  return `<table border="1" cellpadding="4" cellspacing="0"><thead><tr><th>Menge</th><th>Beschreibung</th></tr></thead><tbody>${rows}</tbody></table>`;
}

// Kleiner HTML-Escape-Helper
function escapeHtml(text) {
  return String(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}