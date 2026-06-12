// ============================================================
// Pallet Master Data — GAS JSON API Backend
// Spreadsheet ID: 1SyMaMgL_6mqJYwK1Rc7sgf7HG4SfXgGfUnElE9-FUWg
//
// DEPLOYMENT SETTINGS (wajib):
//   Execute as : Me (your account)
//   Who has access: Anyone, even anonymous
//
// Setelah deploy, salin URL ke variabel GAS_URL di index.html
// ============================================================

const SS_ID = '1SyMaMgL_6mqJYwK1Rc7sgf7HG4SfXgGfUnElE9-FUWg';

const SHEET_CONFIG = {
  PM: {
    sheetName: 'Pallet PM', totalCols: 8,
    keyCol: 0, descCol: 1, uomCol: 5, activeCol: 6, confirmCol: 7,
    targetCols: [
      { label: 'Pcs/Karton',   colIndex: 2 },
      { label: 'Karton/Palet', colIndex: 3 },
      { label: 'Pcs/Palet',    colIndex: 4 },
    ],
    primaryCheck: 4,
  },
  FG: {
    sheetName: 'Pallet FG', totalCols: 8,
    keyCol: 0, descCol: 1, uomCol: 5, activeCol: 6, confirmCol: 7,
    targetCols: [
      { label: 'Pcs/Pack',   colIndex: 2 },
      { label: 'Pack/Palet', colIndex: 3 },
      { label: 'Pcs/pallet', colIndex: 4 },
    ],
    primaryCheck: 4,
  },
  RM: {
    sheetName: 'Pallet RM', totalCols: 10,
    keyCol: 0, descCol: 1, uomCol: 5, activeCol: 6, confirmCol: 9, remarksCol: 7,
    targetCols: [
      { label: 'Ukuran Kemasan', colIndex: 2 },
      { label: 'Kemasan/Palet',  colIndex: 3 },
      { label: 'Bobot/Palet',    colIndex: 4 },
    ],
    primaryCheck: [2, 3, 4],
  },
};

// ── JSON API Entry Point ──────────────────────────────────────
// Menggantikan doGet() yang serve HTML.
// Semua request dari GitHub Pages frontend masuk via GET + ?action=...
function doGet(e) {
  const p = (e && e.parameter) ? e.parameter : {};
  const action = p.action || 'getData';
  let output;

  try {
    switch (action) {

      case 'getData':
        output = getAllData();
        break;

      case 'saveAndConfirm': {
        const values = p.values ? JSON.parse(p.values) : {};
        output = JSON.stringify(saveAndConfirmRow(p.type, parseInt(p.rowIndex), values));
        break;
      }

      case 'confirm':
        output = JSON.stringify(confirmRow(p.type, parseInt(p.rowIndex)));
        break;

      case 'save': {
        const values = p.values ? JSON.parse(p.values) : {};
        output = JSON.stringify(saveRow(p.type, parseInt(p.rowIndex), values));
        break;
      }

      default:
        output = JSON.stringify({ success: false, error: 'Unknown action: ' + action });
    }
  } catch (err) {
    output = JSON.stringify({ success: false, error: err.message });
  }

  return ContentService.createTextOutput(output)
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Read all data ────────────────────────────────────────────
function getAllData() {
  const ss = SpreadsheetApp.openById(SS_ID);
  const result = {};

  for (const [type, cfg] of Object.entries(SHEET_CONFIG)) {
    const sheet = ss.getSheetByName(cfg.sheetName);
    if (!sheet) { result[type] = { error: 'Sheet not found: ' + cfg.sheetName }; continue; }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) { result[type] = { all: [], incomplete: [], needConfirm: [] }; continue; }

    const data = sheet.getRange(2, 1, lastRow - 1, cfg.totalCols).getValues();
    const allItems = [], incomplete = [], needConfirm = [];

    data.forEach((row, rowIdx) => {
      const key = String(row[cfg.keyCol] || '').trim();
      if (!key) return;

      const activeRaw = String(row[cfg.activeCol] || '').trim().toLowerCase();
      if (activeRaw !== 'yes') return;

      const confirm = String(row[cfg.confirmCol] || '').trim();
      const uom     = String(row[cfg.uomCol] || '').trim();
      const lokasi  = cfg.remarksCol !== undefined ? String(row[cfg.remarksCol] || '').trim() : '';

      const item = {
        rowIndex : rowIdx + 2,
        key      : key,
        desc     : String(row[cfg.descCol] || ''),
        uom      : uom,
        confirm  : confirm,
        lokasi   : lokasi,
      };

      cfg.targetCols.forEach(tc => { item[tc.label] = row[tc.colIndex]; });
      allItems.push(item);

      // Cek incomplete
      let isIncomplete = false;
      if (type === 'RM' && lokasi.toUpperCase() === 'RST') {
        isIncomplete = false;
      } else if (Array.isArray(cfg.primaryCheck)) {
        isIncomplete = cfg.primaryCheck.some(ci => {
          const v = row[ci];
          return v === null || v === undefined || String(v).trim() === '';
        });
      } else {
        const v = row[cfg.primaryCheck];
        isIncomplete = v === null || v === undefined || String(v).trim() === '';
      }

      if (isIncomplete) {
        incomplete.push(item);
      } else if (confirm.toLowerCase() === 'cek') {
        if (!(type === 'RM' && lokasi.toUpperCase() === 'RST')) {
          needConfirm.push(item);
        }
      }
    });

    result[type] = { all: allItems, incomplete, needConfirm };
  }

  return JSON.stringify(result);
}

// ── Save row data ────────────────────────────────────────────
function saveRow(type, rowIndex, values) {
  try {
    const ss  = SpreadsheetApp.openById(SS_ID);
    const cfg = SHEET_CONFIG[type];
    const sheet = ss.getSheetByName(cfg.sheetName);
    if (!sheet) return { success: false, error: 'Sheet not found' };

    cfg.targetCols.forEach(tc => {
      if (values[tc.label] !== undefined)
        sheet.getRange(rowIndex, tc.colIndex + 1).setValue(values[tc.label]);
    });

    if (type === 'RM' && values['Lokasi'] !== undefined)
      sheet.getRange(rowIndex, cfg.remarksCol + 1).setValue(values['Lokasi']);

    return { success: true };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ── Confirm row (set Confirm = Yes) ──────────────────────────
function confirmRow(type, rowIndex) {
  try {
    const ss  = SpreadsheetApp.openById(SS_ID);
    const cfg = SHEET_CONFIG[type];
    const sheet = ss.getSheetByName(cfg.sheetName);
    if (!sheet) return { success: false, error: 'Sheet not found' };

    sheet.getRange(rowIndex, cfg.confirmCol + 1).setValue('Yes');
    return { success: true };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ── Save + Confirm sekaligus ──────────────────────────────────
function saveAndConfirmRow(type, rowIndex, values) {
  const r = saveRow(type, rowIndex, values);
  if (!r.success) return r;
  return confirmRow(type, rowIndex);
}
