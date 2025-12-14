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
        orderItems.push({ menge: rowData[i], artikel: headers[i] });
      }
    }
    const anmerkungRoh = rowData[headers.indexOf('Anmerkung')];

    // 1. KI-Aufruf: HTML-Tabelle generieren
    const orderTableHtml = generateOrderTable(orderItems);
    Logger.log("HTML-Tabelle von Gemini erhalten.");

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
2,5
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

// Neue Funktion nur für die Tabelle
function generateOrderTable(items) {
  const itemList = items.map(item => `- ${item.menge} ${item.artikel}`).join('\n');

  const prompt = `
    Deine Aufgabe ist es, aus einer Liste von Bestellposten eine HTML-Tabelle zu erstellen.
    Gib AUSSCHLIESSLICH den reinen HTML-Code für die Tabelle zurück, ohne Markdown-Formatierung wie \`\`\`html und ohne einleitende Sätze.
    Die Tabelle muss einen Rahmen haben (border="1") und die Spalten "Menge" und "Beschreibung".
    
    **Zuordnungstabelle:**
    - helles, bier, gelb → Hofmann Helles 0,5 L
    - weizen → Hofmann Weizen 0,5 L
    - pils → Hofmann Pils 0,333 L
    - cola 0,5 → Cola 0,5 L
    - cola 1 -> Cola 1,0 L
    - silber → Franken Brunnen Silber 0,5 L
    - spezi, spezii → Franken Brunnen Spezi 0,5 L
    - raspa → Franken Brunnen Raspa 0,5 L
    - tee → Franken Brunnen Tee ole
    - iso, isosport → Iso Sport
    - alkoholfrei → Schneider Tab3 alkfrei 0,5 L
    - radler → Hofmann Radler 0,5 L
    - blau → Franken Brunnen Wasser spritzig
    - grün → Franken Brunnen Wasser medium

    **HIER SIND DIE BESTELLPOSTEN:**
    ${itemList}
  `;
  
  let html = callGemini(prompt);
  
  // NEUE ZEILE: Bereinigt die Ausgabe des LLM von Markdown-Code-Blöcken.
  html = html.replace(/```html|```/g, '').trim();
  
  return html;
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