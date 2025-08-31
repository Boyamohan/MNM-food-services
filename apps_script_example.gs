/** Minimal Google Apps Script Web App for logging orders to Sheets
 * 1) Extensions → Apps Script → paste this file
 * 2) Deploy → New deployment → Web app → Execute as Me, Anyone with link
 * 3) Copy the Web App URL and set it in your app config if you later wire checkout
 */
function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActive();
    var sh = ss.getSheetByName('Orders') || ss.insertSheet('Orders');
    if (sh.getLastRow() === 0) {
      sh.appendRow(['ts','total','paymentMode','name','phone','email','address','pincode','notes','items']);
    }
    var itemsStr = (body.items || []).map(function(it){
      return it.qty + 'x ' + it.name + ' (₹' + it.price + ')';
    }).join('; ');
    sh.appendRow([
      body.ts || '',
      body.total || 0,
      body.paymentMode || '',
      body.customer?.name || '',
      body.customer?.phone || '',
      body.customer?.email || '',
      body.customer?.address || '',
      body.customer?.pincode || '',
      body.customer?.notes || '',
      itemsStr
    ]);
    return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false, error: String(err)})).setMimeType(ContentService.MimeType.JSON);
  }
}
