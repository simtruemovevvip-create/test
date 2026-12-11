const SETTING_KEYS = [
  'idfolder',
  'idapiA',
  'idsheetA',
  'idapiB',
  'idsheetB',
  'idapiC',
  'idsheetC',
  'idapiD',
  'idsheetD',
  'logoSystem',
  'nameEng',
  'nameThai',
  'address',
  'taxid',
  'phone',
  'email',
  'bank_name',
  'bank_account',
  'bank_account_name',
  'default_vat',
  'default_wht',
  'quote_terms',
  'invoice_terms',
  'receipt_note'
];

const getSettingsData = () => {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Setting');
  if (!sheet) throw new Error('ไม่พบ Sheet ชื่อ Setting ในไฟล์ main/config');

  const lastRow = Math.max(sheet.getLastRow(), SETTING_KEYS.length);
  const rows = sheet.getRange(1, 1, lastRow, 2).getDisplayValues();
  const settings = {};

  rows.forEach(row => {
    const key = String(row[0] || '').trim();
    if (key) settings[key] = row[1] || '';
  });

  const hasKeyValue = Object.keys(settings).some(key => SETTING_KEYS.includes(key));
  if (!hasKeyValue) {
    const values = sheet.getRange(1, 2, SETTING_KEYS.length, 1).getDisplayValues().flat();
    SETTING_KEYS.forEach((key, index) => settings[key] = values[index] || '');
  }

  SETTING_KEYS.forEach(key => {
    if (settings[key] === undefined) settings[key] = '';
  });

  return settings;
};

const include = (filename) => HtmlService.createHtmlOutputFromFile(filename).getContent();

const doGet = () => {
  const settings = getSettingsData();
  const template = HtmlService.createTemplateFromFile('Index');
  template.apiConfig = Utilities.base64Encode(JSON.stringify(settings), Utilities.Charset.UTF_8);

  const page = template.evaluate()
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setTitle(settings.nameEng || 'Sales Document Management System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  if (settings.logoSystem) page.setFaviconUrl(settings.logoSystem);
  return page;
};
