// =============================================
// GOOGLE APPS SCRIPT - Consultformulier
// Studio Iris van 't Riet - Mini Portretsessie
// =============================================
//
// HOE TE GEBRUIKEN:
//
// 1. Maak een nieuwe Google Sheet aan (sheets.google.com)
// 2. Noem het tabblad "Consulten" (of pas de SHEET_NAME hieronder aan)
// 3. Ga naar Extensies > Apps Script
// 4. Verwijder alle bestaande code en plak deze hele inhoud
// 5. Klik op "Opslaan" (Ctrl+S)
// 6. Klik op "Implementeren" > "Nieuwe implementatie"
//    - Kies type: "Webapp"
//    - Omschrijving: "Consultformulier Mini Portretsessie"
//    - Uitvoeren als: "Ik" (jouw account)
//    - Wie heeft toegang: "Iedereen"
// 7. Klik op "Implementeren"
// 8. Google vraagt om toestemming - klik op "Toegang verlenen"
//    (Als je "This app isn't verified" ziet: klik op "Advanced" > "Go to ... (unsafe)")
// 9. Kopieer de Web-app URL
// 10. Plak die URL in index.html bij GOOGLE_SCRIPT_URL
//
// De kolomkoppen worden automatisch aangemaakt bij de eerste inzending.
// =============================================

const SHEET_NAME = 'Consulten';

function doPost(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME)
      || SpreadsheetApp.getActiveSpreadsheet().insertSheet(SHEET_NAME);

    const data = JSON.parse(e.postData.contents);

    // Kolomkoppen (eerste rij)
    const headers = [
      'Datum/Tijd',
      'Naam ouder',
      'E-mail',
      'Telefoon',
      'Sessiedatum',
      'Naam kind',
      'Leeftijd kind',
      'Extra kinderen',
      'Karakter kind',
      'Bijzonderheden',
      'Achtergrond',
      'Uitsnede',
      'Wensen',
      'Opmerkingen'
    ];

    // Voeg kolomkoppen toe als de sheet leeg is
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);

      // Maak de koprij op
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setFontWeight('bold');
      headerRange.setBackground('#435B65');
      headerRange.setFontColor('#FFFFFF');

      // Stel kolombreedtes in
      sheet.setColumnWidth(1, 160);  // Datum/Tijd
      sheet.setColumnWidth(2, 150);  // Naam ouder
      sheet.setColumnWidth(3, 200);  // E-mail
      sheet.setColumnWidth(4, 130);  // Telefoon
      sheet.setColumnWidth(5, 120);  // Sessiedatum
      sheet.setColumnWidth(6, 120);  // Naam kind
      sheet.setColumnWidth(7, 100);  // Leeftijd
      sheet.setColumnWidth(8, 200);  // Extra kinderen
      sheet.setColumnWidth(9, 250);  // Karakter
      sheet.setColumnWidth(10, 250); // Bijzonderheden
      sheet.setColumnWidth(11, 150); // Achtergrond
      sheet.setColumnWidth(12, 150); // Uitsnede
      sheet.setColumnWidth(13, 300); // Wensen
      sheet.setColumnWidth(14, 300); // Opmerkingen

      // Zet rij 1 vast (freeze)
      sheet.setFrozenRows(1);
    }

    // Voeg de data toe als nieuwe rij
    const row = [
      data.timestamp || new Date().toLocaleString('nl-NL'),
      data.ouder_naam || '',
      data.email || '',
      data.telefoon || '',
      data.sessiedatum || '',
      data.kind_naam || '',
      data.kind_leeftijd || '',
      data.kind_extra || '',
      data.kind_karakter || '',
      data.kind_bijzonderheden || '',
      data.achtergrond || '',
      data.uitsnede || '',
      data.wensen || '',
      data.opmerkingen || ''
    ];

    sheet.appendRow(row);

    // Optioneel: stuur een e-mailnotificatie naar jezelf
    // Verwijder de // aan het begin van de regels hieronder om dit aan te zetten:
    //
    // MailApp.sendEmail({
    //   to: 'info@irisvantriet.nl',
    //   subject: 'Nieuw consultformulier: ' + data.kind_naam,
    //   htmlBody: '<h3>Nieuw consultformulier ontvangen</h3>' +
    //     '<p><strong>Ouder:</strong> ' + data.ouder_naam + '</p>' +
    //     '<p><strong>Kind:</strong> ' + data.kind_naam + ' (' + data.kind_leeftijd + ')</p>' +
    //     '<p><strong>Sessiedatum:</strong> ' + data.sessiedatum + '</p>' +
    //     '<p><strong>Achtergrond:</strong> ' + data.achtergrond + '</p>' +
    //     '<p><strong>Uitsnede:</strong> ' + data.uitsnede + '</p>' +
    //     '<p><a href="' + SpreadsheetApp.getActiveSpreadsheet().getUrl() + '">Bekijk in Google Sheets</a></p>'
    // });

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Nodig voor CORS preflight requests
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', message: 'Consultformulier API actief' }))
    .setMimeType(ContentService.MimeType.JSON);
}
