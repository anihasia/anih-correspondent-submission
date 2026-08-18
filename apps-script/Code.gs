const CONFIG = Object.freeze({
  PROFILE_PHOTO_FOLDER_ID: '1nOWllBFyWI4lHlzyBsUN3vA-XLO1q9a1',
  HERITAGE_PHOTO_FOLDER_ID: '1v9Xdtc7V-b7gAw3nIh0Go432nDnMY2Vs',
  SPREADSHEET_NAME: 'ANIH International Correspondent Submissions',
  SHEET_NAME: 'Submissions'
});

const HEADERS = [
  'submission_id','submitted_at','status','translation_needed',
  'country_zh','country_en','name_zh','name_en','nickname','title_zh','title_en','bio_zh','bio_en',
  'profile_photo_file','profile_photo_file_id','profile_photo_drive_url',
  'heritage_name_zh','heritage_name_en','heritage_country_zh','heritage_country_en','location_zh','location_en',
  'description_zh','description_en','heritage_photo_file','heritage_photo_file_id','heritage_photo_drive_url',
  'image_credit','google_maps','type_zh','type_en','resource_url','record_json','submitted_from','client_time'
];

/** Run once from the Apps Script editor before deployment. */
function setup() {
  const profileFolder = DriveApp.getFolderById(CONFIG.PROFILE_PHOTO_FOLDER_ID);
  const heritageFolder = DriveApp.getFolderById(CONFIG.HERITAGE_PHOTO_FOLDER_ID);
  const spreadsheet = getOrCreateSpreadsheet_();
  const sheet = getOrCreateSheet_(spreadsheet);
  ensureHeaders_(sheet);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  return {
    ok: true,
    spreadsheetUrl: spreadsheet.getUrl(),
    spreadsheetId: spreadsheet.getId(),
    profileFolder: profileFolder.getName(),
    heritageFolder: heritageFolder.getName()
  };
}

function doGet() {
  return HtmlService.createHtmlOutput(
    '<!doctype html><meta charset="utf-8"><title>ANIH Submission API</title>' +
    '<p>ANIH Correspondent Submission endpoint is running.</p>'
  );
}

function doPost(e) {
  let response;
  try {
    const raw = e && e.parameter ? e.parameter.payload : '';
    if (!raw) throw new Error('Missing submission payload.');
    const payload = JSON.parse(raw);

    // Honeypot: silently accept bots without writing data.
    if (String(payload.website || '').trim()) {
      response = { ok: true, submissionId: 'IGNORED' };
    } else {
      response = processSubmission_(payload);
    }
  } catch (error) {
    console.error(error);
    response = {
      ok: false,
      message: 'Submission could not be saved. Please try again or contact the ANIH team.'
    };
  }
  return postMessageResponse_(response);
}

function processSubmission_(payload) {
  validatePayload_(payload);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const now = new Date();
    const submissionId = makeSubmissionId_(now);
    const record = JSON.parse(JSON.stringify(payload.record || {}));
    const baseSlug = sanitizeFilename_(record.id || value_(payload, 'name_en') || value_(payload, 'name_zh') || submissionId);

    const profileFolder = DriveApp.getFolderById(CONFIG.PROFILE_PHOTO_FOLDER_ID);
    const heritageFolder = DriveApp.getFolderById(CONFIG.HERITAGE_PHOTO_FOLDER_ID);

    const profileFile = saveImage_(profileFolder, payload.profileImage, `${baseSlug}-profile`);
    const heritageFile = saveImage_(heritageFolder, payload.heritageImage, `${baseSlug}-heritage`);

    record.photo = `assets/${profileFile.getName()}`;
    if (!record.heritage) record.heritage = {};
    record.heritage.image = `assets/${heritageFile.getName()}`;

    const spreadsheet = getOrCreateSpreadsheet_();
    const sheet = getOrCreateSheet_(spreadsheet);
    ensureHeaders_(sheet);

    const row = {
      submission_id: submissionId,
      submitted_at: Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'),
      status: 'Submitted',
      translation_needed: translationNeeded_(payload) ? 'Yes' : 'No',
      country_zh: value_(payload, 'country_zh'),
      country_en: value_(payload, 'country_en'),
      name_zh: value_(payload, 'name_zh'),
      name_en: value_(payload, 'name_en'),
      nickname: value_(payload, 'nickname'),
      title_zh: value_(payload, 'title_zh'),
      title_en: value_(payload, 'title_en'),
      bio_zh: value_(payload, 'bio_zh'),
      bio_en: value_(payload, 'bio_en'),
      profile_photo_file: profileFile.getName(),
      profile_photo_file_id: profileFile.getId(),
      profile_photo_drive_url: profileFile.getUrl(),
      heritage_name_zh: value_(payload, 'heritage_name_zh'),
      heritage_name_en: value_(payload, 'heritage_name_en'),
      heritage_country_zh: value_(payload, 'heritage_country_zh'),
      heritage_country_en: value_(payload, 'heritage_country_en'),
      location_zh: value_(payload, 'location_zh'),
      location_en: value_(payload, 'location_en'),
      description_zh: value_(payload, 'description_zh'),
      description_en: value_(payload, 'description_en'),
      heritage_photo_file: heritageFile.getName(),
      heritage_photo_file_id: heritageFile.getId(),
      heritage_photo_drive_url: heritageFile.getUrl(),
      image_credit: value_(payload, 'image_credit'),
      google_maps: value_(payload, 'google_maps'),
      type_zh: value_(payload, 'type_zh'),
      type_en: value_(payload, 'type_en'),
      resource_url: value_(payload, 'resource_url'),
      record_json: JSON.stringify(record),
      submitted_from: String(payload.submitted_from || ''),
      client_time: String(payload.client_time || '')
    };

    sheet.appendRow(HEADERS.map(header => safeCell_(row[header])));
    SpreadsheetApp.flush();

    return { ok: true, submissionId };
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('SPREADSHEET_ID');
  if (savedId) {
    try { return SpreadsheetApp.openById(savedId); }
    catch (error) { console.warn('Stored spreadsheet ID is not accessible; creating a new spreadsheet.'); }
  }
  const spreadsheet = SpreadsheetApp.create(CONFIG.SPREADSHEET_NAME);
  props.setProperty('SPREADSHEET_ID', spreadsheet.getId());
  return spreadsheet;
}

function getOrCreateSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    const first = spreadsheet.getSheets()[0];
    if (spreadsheet.getSheets().length === 1 && first.getLastRow() === 0) {
      first.setName(CONFIG.SHEET_NAME);
      sheet = first;
    } else {
      sheet = spreadsheet.insertSheet(CONFIG.SHEET_NAME);
    }
  }
  return sheet;
}

function ensureHeaders_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    return;
  }
  const existing = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), HEADERS.length)).getValues()[0];
  const matches = HEADERS.every((header, index) => existing[index] === header);
  if (!matches) throw new Error('Submission sheet headers do not match the expected schema.');
}

function saveImage_(folder, image, baseName) {
  if (!image || !image.dataUrl) throw new Error(`Missing image: ${baseName}`);
  const match = String(image.dataUrl).match(/^data:(image\/(?:jpeg|png|webp));base64,(.+)$/);
  if (!match) throw new Error(`Unsupported image payload: ${baseName}`);
  const mime = match[1];
  const bytes = Utilities.base64Decode(match[2]);
  const ext = mime === 'image/jpeg' ? 'jpg' : mime.split('/')[1];
  const blob = Utilities.newBlob(bytes, mime, `${baseName}.${ext}`);
  return folder.createFile(blob);
}

function validatePayload_(payload) {
  const requiredPairs = [
    ['name_zh','name_en'], ['bio_zh','bio_en'], ['heritage_name_zh','heritage_name_en'],
    ['heritage_country_zh','heritage_country_en'], ['description_zh','description_en'], ['type_zh','type_en']
  ];
  requiredPairs.forEach(pair => {
    if (!pair.some(key => value_(payload, key))) throw new Error(`Missing required field: ${pair.join('/')}`);
  });
  if (!value_(payload, 'google_maps')) throw new Error('Missing Google Maps URL.');
  if (!payload.profileImage || !payload.profileImage.dataUrl) throw new Error('Missing profile photo.');
  if (!payload.heritageImage || !payload.heritageImage.dataUrl) throw new Error('Missing heritage photo.');
}

function value_(payload, key) {
  return String((payload.values && payload.values[key]) || '').trim();
}

function translationNeeded_(payload) {
  const pairs = [
    ['country_zh','country_en'], ['name_zh','name_en'], ['title_zh','title_en'], ['bio_zh','bio_en'],
    ['heritage_name_zh','heritage_name_en'], ['heritage_country_zh','heritage_country_en'],
    ['location_zh','location_en'], ['description_zh','description_en'], ['type_zh','type_en']
  ];
  return pairs.some(([zh, en]) => Boolean(value_(payload, zh)) !== Boolean(value_(payload, en)));
}

function makeSubmissionId_(date) {
  const stamp = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
  return `ANIH-${stamp}-${Utilities.getUuid().slice(0, 8).toUpperCase()}`;
}

function sanitizeFilename_(value) {
  const cleaned = String(value || '')
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[’']/g, '')
    .replace(/[^a-z0-9\u4e00-\u9fff]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 80);
  return cleaned || `correspondent-${Date.now()}`;
}

// Prevent spreadsheet formula injection from public form input.
function safeCell_(value) {
  if (value === null || value === undefined) return '';
  const text = String(value);
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}

function postMessageResponse_(data) {
  const safeJson = JSON.stringify(data).replace(/</g, '\\u003c');
  const html = `<!doctype html><meta charset="utf-8"><script>` +
    `window.parent.postMessage(${safeJson}, '*');` +
    `<\/script>`;
  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
