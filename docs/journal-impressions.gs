// Journal des impressions JH — à coller dans Extensions > Apps Script du Sheet "GESTION DE CATALOGUE"
function doPost(e) {
  var d = JSON.parse(e.postData.contents);
  var sh = SpreadsheetApp.openById('1rUYWiEHGsbB80IgosQD0J31_fLtQit5_nB9jmZD0rpU').getSheetByName('Journal impressions');
  var now = new Date(), tz = 'Africa/Abidjan';
  var r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, 5).setNumberFormat('@').setValues([[
    Utilities.formatDate(now, tz, 'yyyy-MM-dd'),
    Utilities.formatDate(now, tz, 'HH:mm'),
    String(d.produit),
    '', String(d.dateProd || '')
  ]]);
  sh.getRange(r, 4).setNumberFormat('0').setValue(Number(d.qte));
  return ContentService.createTextOutput('ok');
}
