const SS = SpreadsheetApp.openById('1OG2YreI2pZkjtrz2UVG7ZqSeHaiQ_Jdx6K0k9KDU-PU'); // Replace if ID changes
const ADMIN_EMAILS = ['marionatieno46@gmail.com', 'denridispatch@gmail.com', 'mwanikimartin612@gmail.com']; 
const LOCK_WAIT = 30000; 

function doGet() {
  return HtmlService.createTemplateFromFile('WebApp')
    .evaluate()
    .setTitle('OdaYetu | Denri Inventory') 
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
