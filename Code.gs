/**
 * ============================================================================
 * PROJECT 1: Bank Feed Cleaner, Auto-Categorizer & Duplicate Catcher
 * ============================================================================
 * Self-contained Google Sheets + Apps Script workbook (runs 100% in Drive).
 *
 * HOW TO SET UP (30 SECONDS):
 * 1. Create a blank Google Sheet in Google Drive.
 * 2. Go to Extensions -> Apps Script.
 * 3. Delete any starter code, paste this entire file, and click Save.
 * 4. Select "setupWorkbook" in the toolbar dropdown and click Run.
 *    (Approve permissions once—this script only touches your own Drive/Sheet.)
 * 5. Return to your Sheet: all 6 tabs, formulas, conditional formatting,
 *    sample messy bank CSV data, and the custom "Bank Cleaner" menu are ready.
 * ============================================================================
 */

const CONFIG = {
  EXPORT_FOLDER_NAME: 'Bank_Cleaner_Exports',
  SHEET_START: '01_Start_Here',
  SHEET_RAW: '02_Raw_Bank_CSV',
  SHEET_RULES: '03_Rules_Table',
  SHEET_CLEAN: '04_Cleaned_Feed',
  SHEET_AMA: '05_Ask_My_Accountant',
  SHEET_SUMMARY: '06_Monthly_Summary'
};

/**
 * Adds the custom menu automatically whenever the Sheet is opened.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Bank Cleaner')
    .addItem('1. Initialize / Reset Sample Workbook', 'setupWorkbook')
    .addSeparator()
    .addItem('2. Auto-Map / Normalize Imported Bank CSV', 'normalizeImportedBankCsv')
    .addItem('3. Add Rule from Selected Row', 'addRuleFromSelectedRow')
    .addItem('4. Rebuild Dynamic Cleaning Formulas', 'refreshCleanedFormulas')
    .addSeparator()
    .addItem('5. Export Clean QBO/Xero CSV to Drive', 'exportCleanCsv')
    .addItem('6. Export "Ask My Accountant" CSV to Drive', 'exportAskMyAccountantCsv')
    .addItem('7. Export Monthly Summary PDF to Drive', 'exportSummaryPdf')
    .addToUi();
}

/**
 * Builds all 6 formatted tabs, sample messy bank/card feed, default rules,
 * live Google Sheets formulas, conditional formatting, and executive summary.
 */
function setupWorkbook() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = [
    CONFIG.SHEET_START,
    CONFIG.SHEET_RAW,
    CONFIG.SHEET_RULES,
    CONFIG.SHEET_CLEAN,
    CONFIG.SHEET_AMA,
    CONFIG.SHEET_SUMMARY
  ];

  // Create or clear target sheets
  const sheets = {};
  sheetNames.forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
    } else {
      sh.clear();
      sh.clearConditionalFormatRules();
      sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart().clearDataValidations();
    }
    sheets[name] = sh;
  });

  // Remove default "Sheet1" if it still exists and is empty/unused
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > sheetNames.length) {
    ss.deleteSheet(defaultSheet);
  }

  buildStartHere_(sheets[CONFIG.SHEET_START]);
  buildRawBankSheet_(sheets[CONFIG.SHEET_RAW]);
  buildRulesSheet_(sheets[CONFIG.SHEET_RULES]);
  buildCleanedFeedSheet_(sheets[CONFIG.SHEET_CLEAN]);
  buildAskMyAccountantSheet_(sheets[CONFIG.SHEET_AMA]);
  buildMonthlySummarySheet_(sheets[CONFIG.SHEET_SUMMARY]);

  // Set tab colors for clean visual architecture
  sheets[CONFIG.SHEET_START].setTabColor('#1e293b');
  sheets[CONFIG.SHEET_RAW].setTabColor('#2563eb');      // Blue = Paste Raw Input
  sheets[CONFIG.SHEET_RULES].setTabColor('#0d9488');    // Teal = Editable Rules
  sheets[CONFIG.SHEET_CLEAN].setTabColor('#64748b');    // Gray = Formula Engine
  sheets[CONFIG.SHEET_AMA].setTabColor('#d97706');      // Amber = Needs Review
  sheets[CONFIG.SHEET_SUMMARY].setTabColor('#16a34a');  // Green = Executive Output

  // Order tabs cleanly
  sheetNames.forEach(function (name, idx) {
    ss.setActiveSheet(sheets[name]);
    ss.moveActiveSheet(idx + 1);
  });

  ss.setActiveSheet(sheets[CONFIG.SHEET_SUMMARY]);
  SpreadsheetApp.flush();

  try {
    SpreadsheetApp.getUi().alert(
      'Bank Feed Cleaner Ready!\n\n' +
      '• Paste raw bank/card CSVs into "02_Raw_Bank_CSV"\n' +
      '• Edit keyword rules anytime in "03_Rules_Table"\n' +
      '• Check duplicates & clean feed in "04_Cleaned_Feed"\n' +
      '• Review unknowns in "05_Ask_My_Accountant"\n' +
      '• Use the "Bank Cleaner" menu at the top to add rules or export CSVs/PDFs.'
    );
  } catch (e) {
    // Ignore alert if triggered headless from Apps Script editor without active UI
  }
}

/* ==========================================================================
 * TAB BUILDERS
 * ========================================================================== */

function buildStartHere_(sh) {
  sh.setHiddenGridlines(true);
  sh.setColumnWidth(1, 36);
  sh.setColumnWidth(2, 240);
  sh.setColumnWidth(3, 560);

  sh.getRange('B2:C2').merge()
    .setValue('Bank Feed Cleaner, Auto-Categorizer & Duplicate Catcher')
    .setFontSize(18).setFontWeight('bold').setFontColor('#ffffff')
    .setBackground('#0f172a').setVerticalAlignment('middle');
  sh.setRowHeight(2, 46);

  sh.getRange('B3:C3').merge()
    .setValue('Deterministic Google Sheets + Apps Script workflow — runs 100% inside your own Google Drive.')
    .setFontSize(10.5).setFontColor('#cbd5e1').setBackground('#1e293b')
    .setVerticalAlignment('middle');
  sh.setRowHeight(3, 28);

  const steps = [
    ['Tab / Step', 'How It Works'],
    ['1. 02_Raw_Bank_CSV (Blue)', 'Import or paste ANY raw bank/card CSV (File -> Import -> Replace current sheet). If your bank uses different columns or split Debit/Credit columns (Chase, Amex, Capital One, BofA, etc.), click Bank Cleaner -> Auto-Map / Normalize Imported Bank CSV.'],
    ['2. 03_Rules_Table (Teal)', 'Maintain your keyword-to-COA rules (supports pipe-separated OR terms like AMZN|AMAZON). Top-to-bottom priority—first matching rule wins.'],
    ['3. 04_Cleaned_Feed (Gray)', 'Single-cell BYROW/ARRAYFORMULA engine (no row cap!) strips bank prefixes, store numbers (#0514), and trailing city/state, assigns Clean Payee + COA Code + Category, and flags Same-Date + Same-Amount possible duplicates automatically.'],
    ['4. 05_Ask_My_Accountant (Amber)', 'Auto-filtered list of the 10–15% of transactions that did not match any rule yet. Select any row and use Bank Cleaner -> Add Rule from Selected Row to teach it permanently.'],
    ['5. 06_Monthly_Summary (Green)', 'Month-filterable KPI dashboard (Operating Inflows, Outflows & Net Cash Flow with 1xxx Owner/Internal Transfers separated on their own line, Auto-Categorized %, Duplicates, row-processing check) + QUERY summary grouped by COA Code.'],
    ['6. 1-Click Exports (Top Menu)', 'Use the "Bank Cleaner" menu to export a QBO/Xero-ready CSV, an "Ask My Accountant" CSV, or a formatted Monthly Summary PDF straight to Google Drive.']
  ];

  const range = sh.getRange(5, 2, steps.length, 2);
  range.setValues(steps).setWrap(true).setVerticalAlignment('middle').setFontSize(10.5);
  sh.getRange(5, 2, 1, 2).setBackground('#e2e8f0').setFontWeight('bold').setFontColor('#0f172a');
  sh.getRange(6, 2, steps.length - 1, 1).setFontWeight('bold').setFontColor('#1e293b').setBackground('#f8fafc');
  sh.getRange(6, 3, steps.length - 1, 1).setBackground('#ffffff');
  range.setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  sh.setRowHeight(5, 30);
  for (let r = 6; r < 5 + steps.length; r++) {
    sh.setRowHeight(r, 46);
  }
}

function buildRawBankSheet_(sh) {
  const headers = [['Date', 'Raw_Memo', 'Amount', 'Source_Account']];
  const sampleData = [
    ['2026-11-02', 'ACH CREDIT STRIPE TRANSFER ST-9948102', 4820.50, 'Business Checking'],
    ['2026-11-03', 'POS DEBIT AMZN MKTP US*2R8K190 AMZN.COM/BILL WA', -142.38, 'Business Visa'],
    ['2026-11-04', 'ACH DEBIT GUSTO PAY 482910', -3450.00, 'Business Checking'],
    ['2026-11-05', 'CHECKCARD 0819 FACEBK *8K2M9P3L22 MENLO PARK CA', -620.00, 'Business Visa'],
    ['2026-11-06', 'SQ *BLUE BOTTLE COFFEE AUSTIN TX', -18.45, 'Business Visa'],
    ['2026-11-07', 'DEBIT CARD PURCHASE GOOGLE *WORKSPACE GSUITE_CC', -43.20, 'Business Visa'],
    ['2026-11-08', 'ACH DEBIT INTUIT *QUICKBOOKS ONLINE', -90.00, 'Business Checking'],
    ['2026-11-09', 'ACH CREDIT CLIENT WIRE - HARBOR MILL LLC', 6250.00, 'Business Checking'],
    ['2026-11-10', 'CHECKCARD 0819 MERIDIAN LABS AUSTIN TX', -285.00, 'Business Visa'],
    ['2026-11-11', 'POS DEBIT UBER *TRIP HELP.UBER.COM CA', -34.80, 'Business Visa'],
    ['2026-11-12', 'ACH DEBIT MONTHLY SERVICE FEE', -25.00, 'Business Checking'],
    ['2026-11-13', 'POS DEBIT OFFICE DEPOT #1142 AUSTIN TX', -89.14, 'Business Visa'],
    ['2026-11-14', 'DEBIT CARD PURCHASE ADOBE *CREATIVE CLOUD', -59.99, 'Business Visa'],
    ['2026-11-15', 'ACH CREDIT STRIPE TRANSFER ST-9952014', 3910.25, 'Business Checking'],
    ['2026-11-16', 'TST *TORCHYS TACOS AUSTIN TX', -46.70, 'Business Visa'],
    ['2026-11-17', 'CHECKCARD 0819 DELTA AIR 0062319481022', -412.60, 'Business Visa'],
    ['2026-11-18', 'ACH DEBIT GUSTO PAY 488219', -3450.00, 'Business Checking'],
    ['2026-11-19', 'POS DEBIT AMZN MKTP US*9Q1L042 AMZN.COM/BILL WA', -64.95, 'Business Visa'],
    ['2026-11-20', 'CHECKCARD 0819 REDWOOD DESIGN CO SAN DIEGO CA', -750.00, 'Business Visa'],
    ['2026-11-22', 'ACH DEBIT OWNER TRANSFER TO SAVINGS 4410', -1500.00, 'Business Checking'],
    ['2026-11-24', 'CHECKCARD 0819 FACEBK *9M4P1K8W11 MENLO PARK CA', -580.00, 'Business Visa'],
    ['2026-11-25', 'CHECKCARD 0819 MERIDIAN LABS AUSTIN TX', -142.50, 'Business Visa'],
    ['2026-11-26', 'POS DEBIT HOME DEPOT #0514 AUSTIN TX', -194.22, 'Business Visa'],
    ['2026-11-28', 'ACH DEBIT INTUIT *QUICKBOOKS ONLINE', -90.00, 'Business Checking'],
    ['2026-11-28', 'ACH DEBIT INTUIT *QUICKBOOKS ONLINE', -90.00, 'Business Checking']
  ];

  sh.getRange(1, 1, 1, 4).setValues(headers)
    .setBackground('#1d4ed8').setFontColor('#ffffff').setFontWeight('bold');
  sh.getRange(2, 1, sampleData.length, 4).setValues(sampleData);

  sh.getRange(2, 1, sampleData.length, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(2, 3, sampleData.length, 1).setNumberFormat('$#,##0.00;($#,##0.00);"-"');
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 115);
  sh.setColumnWidth(2, 420);
  sh.setColumnWidth(3, 125);
  sh.setColumnWidth(4, 165);
}

function buildRulesSheet_(sh) {
  const headers = [['Keyword_Pattern (Regex OR "|")', 'Clean_Payee', 'COA_Code', 'Category']];
  const defaultRules = [
    ['STRIPE TRANSFER|CLIENT WIRE|PAYPAL TRANSFER', 'Client & Sales Deposit', '4000', 'Client & Sales Revenue'],
    ['OWNER TRANSFER|TRANSFER TO SAVINGS', 'Internal Bank Transfer', '1090', 'Owner / Internal Transfer'],
    ['AMZN|AMAZON', 'Amazon', '6110', 'Office & Supplies'],
    ['OFFICE DEPOT', 'Office Depot', '6110', 'Office & Supplies'],
    ['STAPLES', 'Staples', '6110', 'Office & Supplies'],
    ['GOOGLE \\*WORKSPACE|ADOBE|QUICKBOOKS|INTUIT|SLACK|NOTION', 'Software Subscription', '6210', 'Software & Subscriptions'],
    ['GUSTO', 'Gusto Payroll', '6300', 'Payroll & Wages'],
    ['FACEBK|FACEBOOK|META ADS|GOOGLE ADS', 'Meta / Paid Ads', '6420', 'Advertising & Marketing'],
    ['BLUE BOTTLE|STARBUCKS|TORCHYS|CHIPOTLE', 'Client / Team Meal', '6510', 'Meals & Entertainment'],
    ['SERVICE FEE|WIRE FEE|BANK FEE', 'Bank Service Fee', '6620', 'Bank & Merchant Fees'],
    ['UBER|LYFT|DELTA AIR|UNITED AIR|SOUTHWEST', 'Business Travel', '6710', 'Travel & Transit']
  ];

  sh.getRange(1, 1, 1, 4).setValues(headers)
    .setBackground('#0f766e').setFontColor('#ffffff').setFontWeight('bold');
  sh.getRange(2, 1, defaultRules.length, 4).setValues(defaultRules);
  sh.getRange(2, 3, defaultRules.length, 1).setNumberFormat('@');
  sh.setFrozenRows(1);

  sh.setColumnWidth(1, 340);
  sh.setColumnWidth(2, 210);
  sh.setColumnWidth(3, 100);
  sh.setColumnWidth(4, 220);
}

function buildCleanedFeedSheet_(sh) {
  const headers = [[
    'Date',
    'Raw_Memo',
    'Amount',
    'Source_Account',
    'Clean_Payee',
    'COA_Code',
    'Category',
    'Status',
    'Duplicate_Flag'
  ]];

  sh.getRange(1, 1, 1, 9).setValues(headers)
    .setBackground('#334155').setFontColor('#ffffff').setFontWeight('bold');
  sh.setFrozenRows(1);

  writeCleanedFormulas_(sh);

  sh.setColumnWidth(1, 105);
  sh.setColumnWidth(2, 330);
  sh.setColumnWidth(3, 115);
  sh.setColumnWidth(4, 145);
  sh.setColumnWidth(5, 195);
  sh.setColumnWidth(6, 95);
  sh.setColumnWidth(7, 200);
  sh.setColumnWidth(8, 150);
  sh.setColumnWidth(9, 165);

  // Open-range conditional formatting for Ask My Accountant + Possible Duplicates (no 200-row cap)
  const statusRange = sh.getRange('H2:H');
  const dupRange = sh.getRange('I2:I');

  const ruleAuto = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('Auto-Categorized')
    .setBackground('#dcfce7').setFontColor('#166534')
    .setRanges([statusRange]).build();

  const ruleAma = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('Ask My Accountant')
    .setBackground('#fef3c7').setFontColor('#92400e').setBold(true)
    .setRanges([statusRange]).build();

  const ruleDup = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('POSSIBLE DUPLICATE')
    .setBackground('#fee2e2').setFontColor('#991b1b').setBold(true)
    .setRanges([dupRange]).build();

  sh.setConditionalFormatRules([ruleAuto, ruleAma, ruleDup]);
}

function writeCleanedFormulas_(sh) {
  const rawName = "'" + CONFIG.SHEET_RAW + "'";
  const rulesName = "'" + CONFIG.SHEET_RULES + "'";

  // Clear any old per-row formulas so single-cell dynamic arrays spill cleanly with zero row cap
  if (sh.getMaxRows() > 1) {
    sh.getRange(2, 1, sh.getMaxRows() - 1, 9).clearContent();
  }

  // Pull all raw rows dynamically via open-range FILTER (inserting/deleting raw rows never causes #REF!)
  sh.getRange('A2').setFormula(
    '=IFERROR(FILTER(' + rawName + '!A2:D,' + rawName + '!A2:A<>""),{"","","",""})'
  );

  // Fallback payee regex: strips noisy bank prefixes, *refs, store codes (#0514), and trailing city/state
  const stateList = 'AL|AK|AZ|AR|CA|CT|DE|FL|GA|HI|ID|IL|IN|IA|KS|KY|LA|ME|MD|MA|MI|MN|MS|MO|MT|NE|NV|NH|NJ|NM|NY|NC|ND|OH|OK|OR|PA|RI|SC|SD|TN|TX|UT|VT|VA|WA|WV|WI|WY';
  const multiCity = 'SAN|LOS|LAS|NEW|FORT|FT|ST|SAINT|SANTA|MENLO|PALM|EL|GRAND|SALT|KANSAS|OKLAHOMA|BATON|LITTLE|DES|COLORADO';
  const coCities = 'DENVER|BOULDER|AURORA|LAKEWOOD|COLORADO SPRINGS|FORT COLLINS|GOLDEN|ARVADA|WESTMINSTER|CENTENNIAL';
  const cityStateRegex =
    '(?i)\\s+(?:(?:(?:' + multiCity + ')\\s+)?[A-Z]{3,}\\s+(?:' + stateList + ')|(?:' + coCities + ')\\s+CO)$';

  const fPayee =
    '=BYROW(B2:B,LAMBDA(m,IF(m="","",IFERROR(' +
      'INDEX(FILTER(' + rulesName + '!$B$2:$B,' + rulesName + '!$A$2:$A<>"",ARRAYFORMULA(REGEXMATCH(UPPER(m),UPPER(' + rulesName + '!$A$2:$A)))),1),' +
      'PROPER(TRIM(REGEXREPLACE(REGEXREPLACE(REGEXREPLACE(REGEXREPLACE(m,' +
        '"(?i)^(POS DEBIT|ACH DEBIT|ACH CREDIT|CHECKCARD \\d+|DEBIT CARD PURCHASE|SQ \\*|TST \\*)\\s*",""),' +
        '"\\*.*$",""),' +
        '"\\s*#\\d+.*$",""),' +
        '"' + cityStateRegex + '","")))))))';

  const fCoa =
    '=BYROW(B2:B,LAMBDA(m,IF(m="","",IFERROR(' +
      'INDEX(FILTER(' + rulesName + '!$C$2:$C,' + rulesName + '!$A$2:$A<>"",ARRAYFORMULA(REGEXMATCH(UPPER(m),UPPER(' + rulesName + '!$A$2:$A)))),1),' +
      '"9999"))))';

  const fCat =
    '=BYROW(B2:B,LAMBDA(m,IF(m="","",IFERROR(' +
      'INDEX(FILTER(' + rulesName + '!$D$2:$D,' + rulesName + '!$A$2:$A<>"",ARRAYFORMULA(REGEXMATCH(UPPER(m),UPPER(' + rulesName + '!$A$2:$A)))),1),' +
      '"Ask My Accountant"))))';

  const fStatus = '=ARRAYFORMULA(IF(B2:B="","",IF(F2:F="9999","Ask My Accountant","Auto-Categorized")))';
  const fDup = '=ARRAYFORMULA(IF(B2:B="","",IF(COUNTIFS(A2:A,A2:A,C2:C,C2:C)>1,"POSSIBLE DUPLICATE","OK")))';

  sh.getRange('E2:I2').setFormulas([[fPayee, fCoa, fCat, fStatus, fDup]]);
  sh.getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  sh.getRange('C2:C').setNumberFormat('$#,##0.00;($#,##0.00);"-"');
  sh.getRange('F2:F').setNumberFormat('@');
}

function buildAskMyAccountantSheet_(sh) {
  const headers = [['Date', 'Raw_Memo', 'Amount', 'Source_Account', 'Suggested_Payee', 'COA_Code', 'Category', 'Duplicate_Flag']];
  sh.getRange(1, 1, 1, 8).setValues(headers)
    .setBackground('#b45309').setFontColor('#ffffff').setFontWeight('bold');
  sh.setFrozenRows(1);

  const cleanName = "'" + CONFIG.SHEET_CLEAN + "'";
  const filterFormula =
    '=IFERROR(FILTER({' +
      cleanName + '!A2:E,' + cleanName + '!F2:G,' + cleanName + '!I2:I' +
    '}, ' + cleanName + '!H2:H="Ask My Accountant"), {"All transactions categorized!","","","","","","",""})';

  sh.getRange('A2').setFormula(filterFormula);
  sh.getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  sh.getRange('C2:C').setNumberFormat('$#,##0.00;($#,##0.00);"-"');

  sh.setColumnWidth(1, 105);
  sh.setColumnWidth(2, 340);
  sh.setColumnWidth(3, 115);
  sh.setColumnWidth(4, 145);
  sh.setColumnWidth(5, 200);
  sh.setColumnWidth(6, 95);
  sh.setColumnWidth(7, 180);
  sh.setColumnWidth(8, 155);
}

function buildMonthlySummarySheet_(sh) {
  sh.setHiddenGridlines(true);
  const rawName = "'" + CONFIG.SHEET_RAW + "'";
  const cleanName = "'" + CONFIG.SHEET_CLEAN + "'";

  sh.getRange('B2:F2').merge()
    .setValue('Monthly Bank Feed Summary & Reconciliation Health')
    .setFontSize(16).setFontWeight('bold').setFontColor('#ffffff')
    .setBackground('#0f172a').setVerticalAlignment('middle');
  sh.setRowHeight(2, 42);

  // Hidden helper column H feeds the dynamic Month dropdown ("All Months" + unique YYYY-MM values)
  sh.getRange('H1').setValue('_Month_Choices');
  sh.getRange('H2').setFormula(
    '={"All Months";IFERROR(SORT(UNIQUE(FILTER(ARRAYFORMULA(TEXT(' + cleanName + '!A2:A,"yyyy-mm")),' + cleanName + '!A2:A<>"")),1,FALSE))}'
  );
  sh.hideColumns(8);

  // Row 3: Month Filter dropdown + Row Processing Health Check
  sh.getRange('B3').setValue('Report Period:')
    .setFontWeight('bold').setFontColor('#0f172a').setBackground('#f1f5f9').setVerticalAlignment('middle');
  const monthCell = sh.getRange('C3');
  monthCell.clearDataValidations();
  monthCell.setValue('All Months')
    .setFontWeight('bold').setFontColor('#0f766e').setBackground('#ecfdf5')
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#0d9488', SpreadsheetApp.BorderStyle.SOLID);
  SpreadsheetApp.flush();
  const monthRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(sh.getRange('H2:H'), true)
    .setAllowInvalid(true)
    .build();
  monthCell.setDataValidation(monthRule);

  sh.getRange('D3').setValue('Row Coverage:')
    .setFontWeight('bold').setFontColor('#475569').setBackground('#f1f5f9')
    .setHorizontalAlignment('right').setVerticalAlignment('middle');
  const coverageCell = sh.getRange('E3:F3').merge();
  coverageCell.setFormula(
    '=IF(COUNTA(' + rawName + '!A2:A)>COUNTIF(' + cleanName + '!H2:H,"?*"),' +
    '"WARNING: "&(COUNTA(' + rawName + '!A2:A)-COUNTIF(' + cleanName + '!H2:H,"?*"))&" rows not processed",' +
    '"All "&COUNTIF(' + cleanName + '!H2:H,"?*")&" rows processed")'
  );
  coverageCell.setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBackground('#dcfce7').setFontColor('#166534');
  sh.setRowHeight(3, 28);

  const monthCond = 'TEXT(' + cleanName + '!A2:A,"yyyy-mm")=$C$3';
  const sumFiltered = function (extraConds) {
    const allConds = [cleanName + '!B2:B<>""'].concat(extraConds);
    const monConds = allConds.concat([monthCond]);
    return (
      '=IF($C$3="All Months",' +
      'IFERROR(SUM(FILTER(' + cleanName + '!C2:C,' + allConds.join(',') + ')),0),' +
      'IFERROR(SUM(FILTER(' + cleanName + '!C2:C,' + monConds.join(',') + ')),0))'
    );
  };
  const countFiltered = function (extraConds) {
    const allConds = [cleanName + '!B2:B<>""'].concat(extraConds);
    const monConds = allConds.concat([monthCond]);
    return (
      '=IF($C$3="All Months",' +
      'IFERROR(ROWS(FILTER(' + cleanName + '!B2:B,' + allConds.join(',') + ')),0),' +
      'IFERROR(ROWS(FILTER(' + cleanName + '!B2:B,' + monConds.join(',') + ')),0))'
    );
  };

  // KPI Cards Row (Operating Cash Flow excludes 1xxx Owner/Internal Transfers!)
  const kpiLabels = [[
    'Operating Inflows',
    'Operating Outflows',
    'Operating Net Cash Flow',
    'Auto-Categorized %',
    'Duplicate Alerts'
  ]];
  const kpiFormulas = [[
    sumFiltered([cleanName + '!C2:C>0', 'LEFT(' + cleanName + '!F2:F,1)<>"1"']),
    sumFiltered([cleanName + '!C2:C<0', 'LEFT(' + cleanName + '!F2:F,1)<>"1"']),
    '=B6+C6',
    '=IFERROR(' +
      '(' + countFiltered([cleanName + '!H2:H="Auto-Categorized"']).slice(1) + ')/' +
      '(' + countFiltered([]).slice(1) + '),0)',
    countFiltered([cleanName + '!I2:I="POSSIBLE DUPLICATE"'])
  ]];

  sh.getRange('B5:F5').setValues(kpiLabels)
    .setBackground('#e2e8f0').setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center');
  sh.getRange('B6:F6').setFormulas(kpiFormulas)
    .setBackground('#f8fafc').setFontWeight('bold').setFontSize(15).setHorizontalAlignment('center');
  sh.setRowHeight(6, 36);

  sh.getRange('B6:D6').setNumberFormat('$#,##0.00;($#,##0.00);"-"');
  sh.getRange('E6').setNumberFormat('0.0%');
  sh.getRange('F6').setNumberFormat('0');
  sh.getRange('B5:F6').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // Row 8: Owner / Internal Transfers (1xxx) separated clearly from Operating Net Cash Flow
  sh.getRange('B8:C8').merge().setValue('Owner / Internal Transfers (1xxx — excluded from Operating Cash Flow):')
    .setFontWeight('bold').setBackground('#e0f2fe').setFontColor('#075985').setVerticalAlignment('middle');
  sh.getRange('D8').setFormula(
    '=' + countFiltered(['LEFT(' + cleanName + '!F2:F,1)="1"']).slice(1) + '&" txns"'
  ).setFontWeight('bold').setBackground('#e0f2fe').setFontColor('#075985').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange('E8:F8').merge()
    .setFormula(sumFiltered(['LEFT(' + cleanName + '!F2:F,1)="1"']))
    .setNumberFormat('$#,##0.00;($#,##0.00);"-"')
    .setFontWeight('bold').setBackground('#e0f2fe').setFontColor('#075985').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(8, 28);

  // Row 9: Ask My Accountant callout bar (filtered by selected Month)
  sh.getRange('B9:C9').merge().setValue('Uncategorized ("Ask My Accountant") Count & Total:')
    .setFontWeight('bold').setBackground('#fef3c7').setFontColor('#92400e').setVerticalAlignment('middle');
  sh.getRange('D9').setFormula(
    '=' + countFiltered([cleanName + '!H2:H="Ask My Accountant"']).slice(1) + '&" txns"'
  ).setFontWeight('bold').setBackground('#fef3c7').setFontColor('#92400e').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange('E9:F9').merge()
    .setFormula(sumFiltered([cleanName + '!H2:H="Ask My Accountant"']))
    .setNumberFormat('$#,##0.00;($#,##0.00);"-"')
    .setFontWeight('bold').setBackground('#fef3c7').setFontColor('#92400e').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(9, 28);

  // Conditional formatting warning if any rows are ever unprocessed
  const warnRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextContains('WARNING')
    .setBackground('#fee2e2').setFontColor('#991b1b').setBold(true)
    .setRanges([sh.getRange('E3:F3')]).build();
  sh.setConditionalFormatRules([warnRule]);

  // Row 11: Category Breakdown via Month-Filtered QUERY
  sh.getRange('B11:F11').merge().setFormula(
    '="Breakdown by Chart of Accounts (COA) — "&$C$3'
  ).setFontSize(12).setFontWeight('bold').setFontColor('#0f172a').setBackground('#e2e8f0').setVerticalAlignment('middle');
  sh.setRowHeight(11, 28);

  const queryClause =
    '"select Col6, Col7, count(Col3), sum(Col3) group by Col6, Col7 order by Col6 ' +
    'label Col6 \'COA Code\', Col7 \'Category\', count(Col3) \'Transactions\', sum(Col3) \'Net Amount\'"';
  const queryFormula =
    '=IF($C$3="All Months",' +
      'IFERROR(QUERY(FILTER(' + cleanName + '!A2:I,' + cleanName + '!B2:B<>""),' + queryClause + ',0),"No transactions yet"),' +
      'IFERROR(QUERY(FILTER(' + cleanName + '!A2:I,' + cleanName + '!B2:B<>"",ARRAYFORMULA(' + monthCond + ')),' + queryClause + ',0),"No transactions for selected period"))';

  sh.getRange('B12').setFormula(queryFormula);
  sh.getRange('B12:E12').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  sh.getRange('E13:E60').setNumberFormat('$#,##0.00;($#,##0.00);"-"');

  sh.setColumnWidth(1, 28);
  sh.setColumnWidth(2, 165);
  sh.setColumnWidth(3, 240);
  sh.setColumnWidth(4, 175);
  sh.setColumnWidth(5, 165);
  sh.setColumnWidth(6, 155);
}

/* ==========================================================================
 * INTERACTIVE MENU ACTIONS
 * ========================================================================== */

/**
 * Auto-detects columns from ANY imported bank/card CSV in 02_Raw_Bank_CSV
 * (Chase, Amex, Capital One, Bank of America, Mercury, split Debit/Credit
 * columns, extra columns, or bank header preambles) and normalizes it into
 * the standard 4-column schema: Date | Raw_Memo | Amount | Source_Account.
 */
function normalizeImportedBankCsv() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSh = ss.getSheetByName(CONFIG.SHEET_RAW);
  const cleanSh = ss.getSheetByName(CONFIG.SHEET_CLEAN);

  const rawValues = rawSh.getDataRange().getValues();
  const result = normalizeBankRows_(rawValues);

  if (!result.ok) {
    ui.alert('Could not auto-map CSV columns:\n\n' + result.error);
    return;
  }

  rawSh.clear();
  rawSh.getRange(1, 1, 1, 4).setValues([['Date', 'Raw_Memo', 'Amount', 'Source_Account']])
    .setBackground('#1d4ed8').setFontColor('#ffffff').setFontWeight('bold');

  if (result.rows.length > 0) {
    rawSh.getRange(2, 1, result.rows.length, 4).setValues(result.rows);
    rawSh.getRange(2, 1, result.rows.length, 1).setNumberFormat('yyyy-mm-dd');
    rawSh.getRange(2, 3, result.rows.length, 1).setNumberFormat('$#,##0.00;($#,##0.00);"-"');
  }

  rawSh.setFrozenRows(1);
  rawSh.setColumnWidth(1, 115);
  rawSh.setColumnWidth(2, 420);
  rawSh.setColumnWidth(3, 125);
  rawSh.setColumnWidth(4, 165);

  // Ensure 04_Cleaned_Feed has plenty of physical rows for dynamic array spillover
  if (cleanSh && result.rows.length + 25 > cleanSh.getMaxRows()) {
    cleanSh.insertRowsAfter(cleanSh.getMaxRows(), (result.rows.length + 25) - cleanSh.getMaxRows());
  }
  SpreadsheetApp.flush();

  ui.alert(
    'Bank CSV Normalized (' + result.rows.length + ' rows)!\n\n' +
    'Detected mapping:\n' +
    '• Date: ' + result.mapping.dateHeader + '\n' +
    '• Memo: ' + result.mapping.memoHeader + '\n' +
    '• Amount: ' + result.mapping.amountHeader + '\n' +
    '• Account: ' + result.mapping.accountHeader + '\n\n' +
    'Switch to "04_Cleaned_Feed" or "06_Monthly_Summary" to review.'
  );
}

/**
 * Pure, testable CSV normalizer that handles varied bank headers, preamble
 * summary lines, split Debit/Credit columns, and accounting currency formats.
 */
function normalizeBankRows_(rawValues) {
  if (!rawValues || rawValues.length < 2) {
    return { ok: false, error: '02_Raw_Bank_CSV has fewer than 2 rows.' };
  }

  const DATE_ALIASES = [
    'date', 'posting date', 'post date', 'transaction date', 'trans date',
    'txn date', 'value date', 'settlement date', 'entry date', 'effective date'
  ];
  const MEMO_ALIASES = [
    'raw memo', 'description', 'transaction description', 'original description',
    'memo', 'merchant', 'merchant name', 'payee', 'payee name', 'name',
    'narrative', 'transaction', 'details'
  ];
  const AMOUNT_ALIASES = [
    'amount', 'transaction amount', 'amt', 'net amount', 'net', 'amount usd'
  ];
  const DEBIT_ALIASES = [
    'debit', 'debits', 'withdrawal', 'withdrawals', 'outflow',
    'charge', 'charges', 'money out', 'paid out', 'spent', 'debit amount'
  ];
  const CREDIT_ALIASES = [
    'credit', 'credits', 'deposit', 'deposits', 'inflow',
    'payment', 'payments', 'money in', 'paid in', 'received', 'credit amount'
  ];
  const ACCOUNT_ALIASES = [
    'source account', 'account', 'account name', 'account number',
    'card no', 'card number', 'card member', 'card', 'source'
  ];

  // Scan first 10 rows to locate the actual table header row (skips BofA/bank preambles)
  let headerRowIdx = -1;
  let colDate = -1, colMemo = -1, colExtraMemo = -1;
  let colAmount = -1, colDebit = -1, colCredit = -1, colAccount = -1;

  const scanLimit = Math.min(10, rawValues.length);
  for (let r = 0; r < scanLimit; r++) {
    const normHeaders = rawValues[r].map(normalizeHeaderKey_);
    const dIdx = findHeaderIndex_(normHeaders, DATE_ALIASES);
    const mIdx = findHeaderIndex_(normHeaders, MEMO_ALIASES);
    const aIdx = findHeaderIndex_(normHeaders, AMOUNT_ALIASES);
    const dbIdx = findHeaderIndex_(normHeaders, DEBIT_ALIASES);
    const crIdx = findHeaderIndex_(normHeaders, CREDIT_ALIASES);

    const hasAmount = aIdx !== -1 || (dbIdx !== -1 && crIdx !== -1);
    if (dIdx !== -1 && mIdx !== -1 && hasAmount) {
      headerRowIdx = r;
      colDate = dIdx;
      colMemo = mIdx;
      colAmount = aIdx;
      colDebit = dbIdx;
      colCredit = crIdx;
      colAccount = findHeaderIndex_(normHeaders, ACCOUNT_ALIASES);

      // If Description and Memo are both present as separate columns, keep both
      const explicitMemoIdx = normHeaders.indexOf('memo');
      if (explicitMemoIdx !== -1 && explicitMemoIdx !== colMemo) {
        colExtraMemo = explicitMemoIdx;
      }
      break;
    }
  }

  if (headerRowIdx === -1) {
    const preview = rawValues[0].map(function (h) { return '"' + String(h || '').trim() + '"'; }).join(', ');
    return {
      ok: false,
      error: 'Expected recognizable Date, Description/Memo, and Amount (or Debit + Credit) headers in the first 10 rows.\nRow 1 headers found: ' + preview
    };
  }

  const origHeaders = rawValues[headerRowIdx].map(function (h) { return String(h || '').trim(); });
  const useSplitDebitCredit = (colAmount === -1) && (colDebit !== -1 && colCredit !== -1);
  const normalizedRows = [];

  for (let i = headerRowIdx + 1; i < rawValues.length; i++) {
    const row = rawValues[i];
    const dateVal = row[colDate];
    const memoBase = String(row[colMemo] === null || row[colMemo] === undefined ? '' : row[colMemo]).trim();
    const memoExtra = colExtraMemo !== -1
      ? String(row[colExtraMemo] === null || row[colExtraMemo] === undefined ? '' : row[colExtraMemo]).trim()
      : '';

    let fullMemo = memoBase;
    if (memoExtra && memoBase.toLowerCase().indexOf(memoExtra.toLowerCase()) === -1) {
      fullMemo = memoBase ? (memoBase + ' - ' + memoExtra) : memoExtra;
    }

    // Skip blank or summary/footer rows
    const dateStr = dateVal instanceof Date ? 'DATE' : String(dateVal === null || dateVal === undefined ? '' : dateVal).trim();
    if (!dateStr || /^(total|beginning balance|ending balance|summary)$/i.test(dateStr) || /^(beginning balance|ending balance|total)/i.test(fullMemo)) {
      continue;
    }

    let amountNum = null;
    if (useSplitDebitCredit) {
      const db = parseCurrencyNumber_(row[colDebit]);
      const cr = parseCurrencyNumber_(row[colCredit]);
      if (db === null && cr === null) continue;
      amountNum = Math.round(((cr !== null ? Math.abs(cr) : 0) - (db !== null ? Math.abs(db) : 0)) * 100) / 100;
    } else {
      amountNum = parseCurrencyNumber_(row[colAmount]);
      if (amountNum === null) continue;
    }

    const acctVal = colAccount !== -1
      ? String(row[colAccount] === null || row[colAccount] === undefined ? '' : row[colAccount]).trim()
      : '';

    normalizedRows.push([
      dateVal,
      fullMemo,
      amountNum,
      acctVal || 'Imported Bank CSV'
    ]);
  }

  return {
    ok: true,
    rows: normalizedRows,
    mapping: {
      dateHeader: origHeaders[colDate],
      memoHeader: colExtraMemo !== -1 ? (origHeaders[colMemo] + ' + ' + origHeaders[colExtraMemo]) : origHeaders[colMemo],
      amountHeader: useSplitDebitCredit ? (origHeaders[colCredit] + ' - ' + origHeaders[colDebit]) : origHeaders[colAmount],
      accountHeader: colAccount !== -1 ? origHeaders[colAccount] : '(default: Imported Bank CSV)'
    }
  };
}

function normalizeHeaderKey_(val) {
  return String(val === null || val === undefined ? '' : val)
    .trim().toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

function findHeaderIndex_(normHeaders, aliases) {
  for (let a = 0; a < aliases.length; a++) {
    const idx = normHeaders.indexOf(aliases[a]);
    if (idx !== -1) return idx;
  }
  return -1;
}

function parseCurrencyNumber_(val) {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') return isNaN(val) ? null : val;
  let s = String(val).trim();
  if (!s || s === '-' || s === '—') return null;

  let negative = false;
  if (/^\(.*\)$/.test(s)) {
    negative = true;
    s = s.slice(1, -1).trim();
  }
  s = s.replace(/^(USD|US\$|CAD|EUR|GBP|\$|€|£)\s*/i, '').replace(/[\$€£,\s]/g, '');
  if (!s) return null;
  const num = Number(s);
  if (isNaN(num)) return null;
  return negative ? -Math.abs(num) : num;
}

/**
 * Rebuilds the single-cell BYROW/ARRAYFORMULA engine in 04_Cleaned_Feed
 * (covers all raw rows automatically with no row cap).
 */
function refreshCleanedFormulas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSh = ss.getSheetByName(CONFIG.SHEET_RAW);
  const cleanSh = ss.getSheetByName(CONFIG.SHEET_CLEAN);
  const neededRows = rawSh.getLastRow() + 25;
  if (neededRows > cleanSh.getMaxRows()) {
    cleanSh.insertRowsAfter(cleanSh.getMaxRows(), neededRows - cleanSh.getMaxRows());
  }
  writeCleanedFormulas_(cleanSh);
  SpreadsheetApp.getUi().alert('Dynamic cleaning formulas rebuilt in ' + CONFIG.SHEET_CLEAN + ' (all rows covered automatically).');
}

/**
 * Select any transaction row in 04_Cleaned_Feed or 05_Ask_My_Accountant to
 * preview matching transactions and append a permanent rule to 03_Rules_Table.
 */
function addRuleFromSelectedRow() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeSh = ss.getActiveSheet();
  const name = activeSh.getName();

  if (name !== CONFIG.SHEET_CLEAN && name !== CONFIG.SHEET_AMA) {
    ui.alert('Select a transaction row in "' + CONFIG.SHEET_CLEAN + '" or "' + CONFIG.SHEET_AMA + '" first.');
    return;
  }

  const row = activeSh.getActiveCell().getRow();
  if (row < 2) {
    ui.alert('Please select a data row (row 2 or below).');
    return;
  }

  const rawMemo = String(activeSh.getRange(row, 2).getValue() || '').trim();
  const suggestedPayee = String(activeSh.getRange(row, 5).getValue() || '').trim();
  if (!rawMemo) {
    ui.alert('The selected row has no Raw_Memo value.');
    return;
  }

  const cleanSh = ss.getSheetByName(CONFIG.SHEET_CLEAN);
  const feedRows = cleanSh ? cleanSh.getDataRange().getDisplayValues() : [];

  // Step 1 + Live Match Preview loop (allows narrowing pattern before saving anything)
  let keyword = '';
  while (true) {
    const kwResp = ui.prompt(
      'Add Categorization Rule (Step 1 of 3)',
      'Raw Memo: "' + rawMemo + '"\n\n' +
      'Enter the keyword/regex pattern to match (e.g., MERIDIAN LABS or AMAZON WEB SERVICES).\n' +
      'You will see a preview of matching transactions before anything is saved:',
      ui.ButtonSet.OK_CANCEL
    );
    if (kwResp.getSelectedButton() !== ui.Button.OK) return;

    const candidate = kwResp.getResponseText().trim();
    if (!candidate) return;

    const preview = previewRuleMatches_(candidate, feedRows, 6);
    if (!preview.ok) {
      ui.alert('Invalid pattern:\n\n' + preview.error + '\n\nPlease try a simpler keyword or valid regex.');
      continue;
    }

    const lines = [];
    if (preview.totalMatches === 0) {
      lines.push('Pattern "' + candidate + '" matches 0 transactions in your current feed.');
    } else {
      lines.push(
        'Pattern "' + candidate + '" matches ' + preview.totalMatches + ' transaction(s) ' +
        '(' + preview.uncategorizedCount + ' currently Ask My Accountant, ' +
        preview.alreadyCategorizedCount + ' already categorized):'
      );
      lines.push('');
      preview.samples.forEach(function (m) {
        lines.push('• ' + m.date + ' | ' + m.memo + ' | ' + m.amount + '  [' + m.category + ']');
      });
      if (preview.totalMatches > preview.samples.length) {
        lines.push('...and ' + (preview.totalMatches - preview.samples.length) + ' more.');
      }
      if (preview.alreadyCategorizedCount > 0) {
        lines.push('');
        lines.push('Note: Rules run top-to-bottom in 03_Rules_Table, so rows already matched by an earlier rule will keep their existing category unless you move this rule above it.');
      }
    }

    lines.push('');
    lines.push('Click YES to keep "' + candidate + '", NO to narrow/edit the pattern, or CANCEL to exit.');

    const confirm = ui.alert(
      'Preview Matches for "' + candidate + '"',
      lines.join('\n'),
      ui.ButtonSet.YES_NO_CANCEL
    );

    if (confirm === ui.Button.YES) {
      keyword = candidate;
      break;
    } else if (confirm === ui.Button.NO) {
      continue;
    } else {
      return;
    }
  }

  const payeeResp = ui.prompt(
    'Add Categorization Rule (Step 2 of 3)',
    'Pattern: "' + keyword + '"\n\nEnter Clean Payee name (leave blank to use "' + suggestedPayee + '"):',
    ui.ButtonSet.OK_CANCEL
  );
  if (payeeResp.getSelectedButton() !== ui.Button.OK) return;
  const cleanPayee = payeeResp.getResponseText().trim() || suggestedPayee;

  const coaResp = ui.prompt(
    'Add Categorization Rule (Step 3 of 3)',
    'Enter COA Code and Category separated by a comma (e.g., 6800, Contractors & Professional Fees):',
    ui.ButtonSet.OK_CANCEL
  );
  if (coaResp.getSelectedButton() !== ui.Button.OK) return;
  const parts = coaResp.getResponseText().split(',');
  const coaCode = (parts[0] || '6900').trim();
  const category = (parts.slice(1).join(',') || 'General Business Expense').trim();

  const rulesSh = ss.getSheetByName(CONFIG.SHEET_RULES);
  const nextRow = rulesSh.getLastRow() + 1;
  rulesSh.getRange(nextRow, 1, 1, 4).setValues([[keyword, cleanPayee, coaCode, category]]);
  rulesSh.getRange(nextRow, 3).setNumberFormat('@');
  SpreadsheetApp.flush();

  ui.alert('Rule saved for "' + keyword + '"! Matching transactions across the sheet just updated automatically.');
}

/**
 * Pure, testable helper that previews transactions matching a candidate rule
 * pattern against 04_Cleaned_Feed display rows before anything is written.
 */
function previewRuleMatches_(pattern, feedDisplayRows, maxSamples) {
  const limit = maxSamples || 6;
  let regex;
  try {
    regex = new RegExp(pattern, 'i');
  } catch (err) {
    return { ok: false, error: String(err.message || err) };
  }

  const matches = [];
  let uncategorizedCount = 0;
  let alreadyCategorizedCount = 0;

  for (let i = 1; i < (feedDisplayRows ? feedDisplayRows.length : 0); i++) {
    const r = feedDisplayRows[i];
    const dateStr = String(r[0] || '').trim();
    const memo = String(r[1] || '').trim();
    if (!dateStr || !memo) continue;

    if (regex.test(memo)) {
      const amount = String(r[2] || '').trim();
      const category = String(r[6] || 'Ask My Accountant').trim();
      const status = String(r[7] || '').trim();
      if (status === 'Ask My Accountant') {
        uncategorizedCount++;
      } else {
        alreadyCategorizedCount++;
      }
      matches.push({ date: dateStr, memo: memo, amount: amount, category: category });
    }
  }

  return {
    ok: true,
    totalMatches: matches.length,
    uncategorizedCount: uncategorizedCount,
    alreadyCategorizedCount: alreadyCategorizedCount,
    samples: matches.slice(0, limit)
  };
}

/**
 * Exports all non-empty rows from 04_Cleaned_Feed as a clean QBO/Xero-ready CSV.
 */
function exportCleanCsv() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CONFIG.SHEET_CLEAN);
  const values = sh.getDataRange().getDisplayValues();
  const rows = [['Date', 'Payee', 'Memo', 'Amount', 'COA_Code', 'Category', 'Account', 'Duplicate_Flag']];

  for (let i = 1; i < values.length; i++) {
    if (!values[i][0]) continue;
    rows.push([
      values[i][0], // Date
      values[i][4], // Clean_Payee
      values[i][1], // Raw_Memo
      values[i][2], // Amount
      values[i][5], // COA_Code
      values[i][6], // Category
      values[i][3], // Source_Account
      values[i][8]  // Duplicate_Flag
    ]);
  }

  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HHmm');
  const file = saveCsvToDrive_('Clean_Bank_Feed_QBO_Xero_' + stamp + '.csv', rows);
  showFileLinkDialog_('Clean QBO/Xero CSV Exported', file);
}

/**
 * Exports ONLY uncategorized "Ask My Accountant" rows as a separate CSV.
 */
function exportAskMyAccountantCsv() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CONFIG.SHEET_CLEAN);
  const values = sh.getDataRange().getDisplayValues();
  const rows = [['Date', 'Raw_Memo', 'Amount', 'Source_Account', 'Suggested_Payee', 'Duplicate_Flag']];

  for (let i = 1; i < values.length; i++) {
    if (values[i][7] === 'Ask My Accountant') {
      rows.push([values[i][0], values[i][1], values[i][2], values[i][3], values[i][4], values[i][8]]);
    }
  }

  if (rows.length === 1) {
    SpreadsheetApp.getUi().alert('Zero "Ask My Accountant" transactions left—nothing to export!');
    return;
  }

  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HHmm');
  const file = saveCsvToDrive_('Ask_My_Accountant_' + stamp + '.csv', rows);
  showFileLinkDialog_('"Ask My Accountant" CSV Exported (' + (rows.length - 1) + ' rows)', file);
}

/**
 * Exports 06_Monthly_Summary as a clean landscape PDF straight to Google Drive.
 */
function exportSummaryPdf() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const summarySh = ss.getSheetByName(CONFIG.SHEET_SUMMARY);
  SpreadsheetApp.flush();

  const url =
    'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?' +
    'format=pdf&size=letter&portrait=false&fitw=true&sheetnames=false&printtitle=false&' +
    'pagenumbers=false&gridlines=false&fzr=false&gid=' + summarySh.getSheetId();

  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    SpreadsheetApp.getUi().alert('PDF export failed (HTTP ' + response.getResponseCode() + '). Make sure the file is saved in Drive.');
    return;
  }

  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HHmm');
  const folder = getOrCreateFolder_(CONFIG.EXPORT_FOLDER_NAME);
  const blob = response.getBlob().setName('Monthly_Bank_Summary_' + stamp + '.pdf');
  const file = folder.createFile(blob);
  showFileLinkDialog_('Monthly Summary PDF Exported', file);
}

/* ==========================================================================
 * DRIVE & CSV HELPERS
 * ========================================================================== */

function getOrCreateFolder_(folderName) {
  const iter = DriveApp.getFoldersByName(folderName);
  return iter.hasNext() ? iter.next() : DriveApp.createFolder(folderName);
}

function saveCsvToDrive_(fileName, rows) {
  const csvText = rows.map(function (row) {
    return row.map(function (cell) {
      const s = String(cell === null || cell === undefined ? '' : cell);
      return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    }).join(',');
  }).join('\r\n');

  const folder = getOrCreateFolder_(CONFIG.EXPORT_FOLDER_NAME);
  return folder.createFile(fileName, csvText, MimeType.CSV);
}

function showFileLinkDialog_(title, file) {
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;padding:8px;line-height:1.5;">' +
    '<p style="margin:0 0 10px 0;">Saved to Google Drive folder <b>' + CONFIG.EXPORT_FOLDER_NAME + '</b>:</p>' +
    '<p style="margin:0 0 14px 0;"><a href="' + file.getUrl() + '" target="_blank" ' +
    'style="display:inline-block;padding:8px 14px;background:#0f172a;color:#fff;text-decoration:none;border-radius:6px;font-weight:bold;">' +
    'Open ' + file.getName() + '</a></p>' +
    '</div>'
  ).setWidth(420).setHeight(130);
  SpreadsheetApp.getUi().showModalDialog(html, title);
}
