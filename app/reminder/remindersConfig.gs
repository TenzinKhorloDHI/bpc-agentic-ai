/**
 * POIMS monthly reminder emails: configuration.
 *
 *   REM_ENV       'dev' reads your converted copies of the division sheets, 'prod' reads BPC's.
 *   REM_TEST_MODE true sends every email to REM_TEST_RECIPIENTS only, with a banner naming the real recipients.
 *                 Set it to false only when you want the real offices and the GM to receive them.
 *
 * Recipients of each division email (from BPC, 1 Dec 2026):
 *   the ESD office address below + the POI users of that ESD and of its ESSDs (REM_POI_USERS).
 * An email is sent only when the division has pending or incomplete records for the previous month.
 * The DCSD GM gets one summary of all divisions every month.
 */
const REM_ENV = 'prod';
const REM_TEST_MODE = true;   // set to false only when the real offices and the GM should receive the emails
const REM_TEST_RECIPIENTS = ['tester@example.org'];

const REM_GM_EMAIL = 'dcsd-gm@example.org';   // DCSD GM: monthly summary by division
const REM_SENDER_NAME = 'POIMS';
const REM_SEND_DAY = 1;                       // day of the month the trigger runs
const REM_SEND_HOUR = 9;                      // hour (Asia/Thimphu)
const REM_LOG_TAB = 'ReminderLog';            // created in the login spreadsheet (SS_ID in Code.gs)

// The 19 divisions, named as in the outage form. dev/prod = that division's Tripping Database sheet.
const REM_DIVISIONS = {
  'Bumthang':         { dev: 'DEV_BUMTHANG_TRIP_SHEET_ID', prod: 'PROD_BUMTHANG_TRIP_SHEET_ID', office: 'esd-bumthang@example.org' },
  'Chhukha':          { dev: 'DEV_CHHUKHA_TRIP_SHEET_ID', prod: 'PROD_CHHUKHA_TRIP_SHEET_ID', office: 'esd-chhukha@example.org' },
  'Dagana':           { dev: 'DEV_DAGANA_TRIP_SHEET_ID', prod: 'PROD_DAGANA_TRIP_SHEET_ID', office: 'esd-dagana@example.org' },
  'Haa':              { dev: 'DEV_HAA_TRIP_SHEET_ID', prod: 'PROD_HAA_TRIP_SHEET_ID', office: 'esd-haa@example.org' },
  'Lhuentse':         { dev: 'DEV_LHUENTSE_TRIP_SHEET_ID', prod: 'PROD_LHUENTSE_TRIP_SHEET_ID', office: 'esd-lhuentse@example.org' },
  'Mongar':           { dev: 'DEV_MONGAR_TRIP_SHEET_ID', prod: 'PROD_MONGAR_TRIP_SHEET_ID', office: 'esd-mongar@example.org' },
  'Paro':             { dev: 'DEV_PARO_TRIP_SHEET_ID', prod: 'PROD_PARO_TRIP_SHEET_ID', office: 'esd-paro@example.org' },
  'Pema Gatshel':     { dev: 'DEV_PEMA_GATSHEL_TRIP_SHEET_ID', prod: 'PROD_PEMA_GATSHEL_TRIP_SHEET_ID', office: 'esd-pema-gatshel@example.org' },
  'Punakha':          { dev: 'DEV_PUNAKHA_TRIP_SHEET_ID', prod: 'PROD_PUNAKHA_TRIP_SHEET_ID', office: 'esd-punakha@example.org' },
  'Samdrup Jongkhar': { dev: 'DEV_SAMDRUP_JONGKHAR_TRIP_SHEET_ID', prod: 'PROD_SAMDRUP_JONGKHAR_TRIP_SHEET_ID', office: 'esd-samdrup-jongkhar@example.org' },
  'Samtse':           { dev: 'DEV_SAMTSE_TRIP_SHEET_ID', prod: 'PROD_SAMTSE_TRIP_SHEET_ID', office: 'esd-samtse@example.org' },
  'Sarpang':          { dev: 'DEV_SARPANG_TRIP_SHEET_ID', prod: 'PROD_SARPANG_TRIP_SHEET_ID', office: 'esd-sarpang@example.org' },
  'Thimphu':          { dev: 'DEV_THIMPHU_TRIP_SHEET_ID', prod: 'PROD_THIMPHU_TRIP_SHEET_ID', office: 'esd-thimphu@example.org' },
  'Trashi Yangtse':   { dev: 'DEV_TRASHI_YANGTSE_TRIP_SHEET_ID', prod: 'PROD_TRASHI_YANGTSE_TRIP_SHEET_ID', office: 'esd-trashi-yangtse@example.org' },
  'Trashigang':       { dev: 'DEV_TRASHIGANG_TRIP_SHEET_ID', prod: 'PROD_TRASHIGANG_TRIP_SHEET_ID', office: 'esd-trashigang@example.org' },
  'Trongsa':          { dev: 'DEV_TRONGSA_TRIP_SHEET_ID', prod: 'PROD_TRONGSA_TRIP_SHEET_ID', office: 'esd-trongsa@example.org' },
  'Tsirang':          { dev: 'DEV_TSIRANG_TRIP_SHEET_ID', prod: 'PROD_TSIRANG_TRIP_SHEET_ID', office: 'esd-tsirang@example.org' },
  'Wangdue Phodrang': { dev: 'DEV_WANGDUE_PHODRANG_TRIP_SHEET_ID', prod: 'PROD_WANGDUE_PHODRANG_TRIP_SHEET_ID', office: 'esd-wangdue-phodrang@example.org' },
  'Zhemgang':         { dev: 'DEV_ZHEMGANG_TRIP_SHEET_ID', prod: 'PROD_ZHEMGANG_TRIP_SHEET_ID', office: 'esd-zhemgang@example.org' }
};

// How an office written in the Users tab ("ESD S/J", "ESSD, Gedu", ...) maps to a division.
// Keys are lower case with spaces, punctuation and a leading "esd"/"essd" removed.
// The ESSD lines are our best understanding of BPC's structure: please confirm them with BPC.
const REM_OFFICE_TO_DIVISION = {
  bumthang: 'Bumthang', chhukha: 'Chhukha', phuentsholing: 'Chhukha', pling: 'Chhukha',
  dagana: 'Dagana', haa: 'Haa', lhuentse: 'Lhuentse', mongar: 'Mongar', paro: 'Paro',
  pemagatshel: 'Pema Gatshel', punakha: 'Punakha',
  samdrupjongkhar: 'Samdrup Jongkhar', sj: 'Samdrup Jongkhar', sjongkhar: 'Samdrup Jongkhar',
  samtse: 'Samtse', sarpang: 'Sarpang', gelephu: 'Sarpang', thimphu: 'Thimphu',
  trashiyangtse: 'Trashi Yangtse', tashiyangtse: 'Trashi Yangtse', yangtse: 'Trashi Yangtse',
  trashigang: 'Trashigang', tashigang: 'Trashigang', trongsa: 'Trongsa', tsirang: 'Tsirang',
  wangdue: 'Wangdue Phodrang', wangduephodrang: 'Wangdue Phodrang', zhemgang: 'Zhemgang',
  // ESSD sub-offices
  dorokha: 'Samtse', tashicholing: 'Samtse',
  jomotshangkha: 'Samdrup Jongkhar', samdrupcholing: 'Samdrup Jongkhar',
  panbang: 'Zhemgang', phobjikha: 'Wangdue Phodrang', tangmachu: 'Lhuentse',
  wamrong: 'Trashigang', gasa: 'Punakha', gedu: 'Chhukha'
};

// The POI user of each office (from BPC's user list). Replace the example addresses with the real ones; edit here when a POI user changes.
// Each address is added to the email of the division its office maps to.
const REM_POI_USERS = [
  ['ESD Bumthang', 'poi-esd-bumthang@example.org'],
  ['ESD Dagana', 'poi-esd-dagana@example.org'],
  ['ESD Gelephu', 'poi-esd-gelephu@example.org'],
  ['ESD Haa', 'poi-esd-haa@example.org'],
  ['ESD Lhuentse', 'poi-esd-lhuentse@example.org'],
  ['ESD Mongar', 'poi-esd-mongar@example.org'],
  ['ESD Paro', 'poi-esd-paro@example.org'],
  ['ESD Pemagatshel', 'poi-esd-pemagatshel@example.org'],
  ['ESD Phuentsholing', 'poi-esd-phuentsholing@example.org'],
  ['ESD Punakha', 'poi-esd-punakha@example.org'],
  ['ESD S/J', 'poi-esd-s-j@example.org'],
  ['ESD Samtse', 'poi-esd-samtse@example.org'],
  ['ESD Thimphu', 'poi-esd-thimphu@example.org'],
  ['ESD Trashigang', 'poi-esd-trashigang@example.org'],
  ['ESD Trashiyangtse', 'poi-esd-trashiyangtse@example.org'],
  ['ESD Trongsa', 'poi-esd-trongsa@example.org'],
  ['ESD Tsirang', 'poi-esd-tsirang@example.org'],
  ['ESD Wangdue', 'poi-esd-wangdue@example.org'],
  ['ESD Zhemgang', 'poi-esd-zhemgang@example.org'],
  ['ESSD Dorokha', 'poi-essd-dorokha@example.org'],
  ['ESSD Gasa', 'poi-essd-gasa@example.org'],
  ['ESSD Gedu', 'poi-essd-gedu@example.org'],
  ['ESSD Jomotshangkha', 'poi-essd-jomotshangkha@example.org'],
  ['ESSD Panbang', 'poi-essd-panbang@example.org'],
  ['ESSD Phobjikha', 'poi-essd-phobjikha@example.org'],
  ['ESSD Samdrupcholing', 'poi-essd-samdrupcholing@example.org'],
  ['ESSD Tangmachu', 'poi-essd-tangmachu@example.org'],
  ['ESSD Tashicholing', 'poi-essd-tashicholing@example.org'],
  ['ESSD Wamrong', 'poi-essd-wamrong@example.org']
];

// The 16 fields marked * on the outage form, with their column in ESDtripData / TDtripData (1 = column A).
// A record with any of these blank counts as incomplete.
const REM_MANDATORY = [
  ['Substation', 4], ['Feeder', 5], ['Tripping point', 6], ['Relay indication', 7],
  ['Trip time', 8], ['Restore time', 9], ['Duration', 10], ['Customers affected', 11],
  ['Weather', 14], ['Outage type', 22], ['Root cause', 23], ['Detail remarks', 24],
  ['Responsible person', 25], ['Area affected', 30], ['Fault location', 31], ['Fault control', 32]
];
