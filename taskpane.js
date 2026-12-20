/* global Office, Excel */
let monitoring = false;
let busy = false;
let scanRequested = false;
const SHEET_NAMES = ["Entrada NF", "Saída NF"];
const registeredSheets = [];
const registeredHandlers = new Map();
const pendingChanges = [];
const FIRST_DATA_ROW = 3;
const LAST_DATA_ROW = 1455;
const BANK_FIRST_DATA_ROW = 2;
const BANK_LAST_DATA_ROW = 5000;

Office.onReady(async () => {
  Office.actions.associate("startMonitoring", startMonitoring);
  Office.actions.associate("stopMonitoring", stopMonitoring);
  Office.actions.associate("showTaskpane", showTaskpane);

  document.getElementById("start").addEventListener("click", startMonitoring);
  document.getElementById("stop").addEventListener("click", stopMonitoring);
  document.getElementById("enableAuto").addEventListener("click", enableAutoStart);
  document.getElementById("disableAuto").addEventListener("click", disableAutoStart);

  setStatus("Suplemento conectado. Monitoramento desligado.");

  const autoStart = Office.context.document.settings.get("ControleMotoristasAutoStart") === true;
  if (autoStart) {
    await startMonitoring();
    try { await Office.addin.hide(); } catch (e) { console.warn(e); }
  }
});

function setStatus(message, type = "") {
  const el = document.getElementById("status");
  if (!el) return;
  el.textContent = message;
  el.className = "status " + type;
}

async function startMonitoring() {
  if (monitoring) {
    setStatus("Monitoramento das abas Entrada NF e Saída NF já está ativo.", "running");
    return;
  }
  try {
    await Excel.run(async (context) => {
      for (const name of SHEET_NAMES) {
        const sheet = context.workbook.worksheets.getItem(name);
        const handler = (eventArgs) => onWorksheetChanged(name, eventArgs);
        sheet.onChanged.add(handler);
        registeredHandlers.set(name, handler);
      }
      await context.sync();
    });
    registeredSheets.splice(0, registeredSheets.length, ...SHEET_NAMES);
    monitoring = true;
    await scanAndMark();
    setStatus("Monitoramento ativo nas duas abas e banco de motoristas conectado.", "running");
  } catch (error) {
    setStatus("Não foi possível iniciar: " + (error.message || error), "error");
    console.error(error);
  }
}

async function stopMonitoring() {
  try {
    if (registeredSheets.length) {
      await Excel.run(async (context) => {
        for (const name of registeredSheets) {
          const handler = registeredHandlers.get(name);
          if (handler) context.workbook.worksheets.getItem(name).onChanged.remove(handler);
        }
        await context.sync();
      });
    }
  } catch (error) {
    console.warn("Falha ao remover eventos:", error);
  }
  registeredSheets.length = 0;
  registeredHandlers.clear();
  pendingChanges.length = 0;
  monitoring = false;
  setStatus("Monitoramento desligado nas duas abas.");
}

async function onWorksheetChanged(sheetName, eventArgs) {
  if (!monitoring) return;
  pendingChanges.push({ sheetName, address: eventArgs && eventArgs.address ? eventArgs.address : "" });
  await scanAndMark();
}

async function scanAndMark() {
  if (busy) {
    scanRequested = true;
    return;
  }
  busy = true;
  try {
    do {
      scanRequested = false;
      const changes = pendingChanges.splice(0, pendingChanges.length);
      await Excel.run(async (context) => {
        for (const name of SHEET_NAMES) {
          const sheet = context.workbook.worksheets.getItem(name);
          const statuses = sheet.getRange(`H${FIRST_DATA_ROW}:H${LAST_DATA_ROW}`);
          const markers = sheet.getRange(`I${FIRST_DATA_ROW}:I${LAST_DATA_ROW}`);
          statuses.load("values");
          markers.load("values");
          await context.sync();

          for (let i = 0; i < statuses.values.length; i++) {
            const status = String(statuses.values[i][0] ?? "").trim().toLowerCase();
            const marker = String(markers.values[i][0] ?? "").trim();
            if (status === "adentrou" && marker === "") {
              sheet.getRange("I" + (i + FIRST_DATA_ROW)).values = [["X"]];
            }
          }
        }
        await context.sync();
      });
      await syncDriverDatabase(changes);
    } while (scanRequested || pendingChanges.length > 0);
  } catch (error) {
    console.error("Erro ao verificar as abas:", error);
    setStatus("Erro ao verificar a planilha: " + (error.message || error), "error");
  } finally {
    busy = false;
  }
}

function normalizeCnh(value) {
  return String(value ?? "").replace(/\D/g, "");
}

function cellText(value) {
  return String(value ?? "").trim();
}

function columnNumber(letters) {
  let number = 0;
  for (const char of letters) number = number * 26 + char.charCodeAt(0) - 64;
  return number;
}

function parseChangedRange(address) {
  const matches = [...String(address || "").toUpperCase().matchAll(/\$?([A-Z]{1,3})\$?(\d+)/g)];
  if (!matches.length) return { firstRow: FIRST_DATA_ROW, lastRow: LAST_DATA_ROW, firstCol: 1, lastCol: 16384 };
  const rows = matches.map(match => Number(match[2]));
  const cols = matches.map(match => columnNumber(match[1]));
  return {
    firstRow: Math.max(FIRST_DATA_ROW, Math.min(...rows)),
    lastRow: Math.min(LAST_DATA_ROW, Math.max(...rows)),
    firstCol: Math.min(...cols),
    lastCol: Math.max(...cols)
  };
}

async function syncDriverDatabase(changes) {
  await Excel.run(async (context) => {
    const bank = context.workbook.worksheets.getItem("Banco de Motoristas");
    const bankRange = bank.getRange(`A${BANK_FIRST_DATA_ROW}:E${BANK_LAST_DATA_ROW}`);
    bankRange.load("values");

    const sheets = new Map();
    for (const name of SHEET_NAMES) {
      const sheet = context.workbook.worksheets.getItem(name);
      const dataRange = sheet.getRange(`J${FIRST_DATA_ROW}:N${LAST_DATA_ROW}`);
      dataRange.load("values");
      sheets.set(name, { sheet, dataRange });
    }
    await context.sync();

    const bankValues = bankRange.values;
    const records = new Map();
    let nextBankRow = BANK_FIRST_DATA_ROW;
    for (let i = 0; i < bankValues.length; i++) {
      const key = normalizeCnh(bankValues[i][0]);
      if (key) {
        if (!records.has(key)) records.set(key, { row: BANK_FIRST_DATA_ROW + i, values: bankValues[i].slice(0, 5) });
        nextBankRow = BANK_FIRST_DATA_ROW + i + 1;
      }
    }

    const changesBySheet = new Map();
    for (const change of changes) {
      if (!changesBySheet.has(change.sheetName)) changesBySheet.set(change.sheetName, []);
      changesBySheet.get(change.sheetName).push(parseChangedRange(change.address));
    }

    for (const [name, entry] of sheets) {
      const { sheet, dataRange } = entry;
      const rowRanges = changesBySheet.get(name) || [];
      const rowsToProcess = new Set();
      const columnRanges = new Map();

      if (!changes.length) {
        for (let row = FIRST_DATA_ROW; row <= LAST_DATA_ROW; row++) rowsToProcess.add(row);
      } else {
        for (const range of rowRanges) {
          if (range.lastRow < range.firstRow || range.lastCol < 10 || range.firstCol > 14) continue;
          for (let row = range.firstRow; row <= range.lastRow; row++) {
            rowsToProcess.add(row);
            const prior = columnRanges.get(row);
            if (prior) {
              prior.firstCol = Math.min(prior.firstCol, range.firstCol);
              prior.lastCol = Math.max(prior.lastCol, range.lastCol);
            } else columnRanges.set(row, { firstCol: range.firstCol, lastCol: range.lastCol });
          }
        }
      }

      for (const row of rowsToProcess) {
        const values = dataRange.values[row - FIRST_DATA_ROW];
        const cnh = normalizeCnh(values[0]);
        if (!cnh) continue;
        const record = records.get(cnh);
        const changed = columnRanges.get(row);
        const changedCnh = !!changed && changed.firstCol <= 10 && changed.lastCol >= 10;
        const changedDetails = !!changed && changed.lastCol >= 11 && changed.firstCol <= 14;
        const details = values.slice(1, 5).map(cellText);
        const complete = details.every(value => value !== "");

        if (!changed) {
          if (record && details.every(value => value === "")) {
            sheet.getRange(`K${row}:N${row}`).values = [record.values.slice(1, 5)];
          }
          continue;
        }

        if (changedCnh && record) {
          sheet.getRange(`K${row}:N${row}`).values = [record.values.slice(1, 5)];
          continue;
        }

        if (changedCnh && !record && !changedDetails) {
          sheet.getRange(`K${row}:N${row}`).clear(Excel.ClearApplyTo.contents);
          continue;
        }

        if (complete && (changedDetails || (changedCnh && !record))) {
          const newRecord = [values[0], values[1], values[2], values[3], values[4]];
          if (record) {
            bank.getRange(`A${record.row}:E${record.row}`).values = [newRecord];
            record.values = newRecord;
          } else {
            if (nextBankRow > BANK_LAST_DATA_ROW) throw new Error("O Banco de Motoristas atingiu o limite de 5.000 linhas. Amplie o intervalo no suplemento.");
            bank.getRange(`A${nextBankRow}:E${nextBankRow}`).values = [newRecord];
            records.set(cnh, { row: nextBankRow, values: newRecord });
            nextBankRow++;
          }
        }
      }
    }
    await context.sync();
  });
}

async function saveSetting(key, value) {
  Office.context.document.settings.set(key, value);
  await new Promise((resolve, reject) => {
    Office.context.document.settings.saveAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
      else reject(result.error);
    });
  });
}

async function enableAutoStart() {
  try {
    await saveSetting("ControleMotoristasAutoStart", true);
    await saveSetting("Office.AutoShowTaskpaneWithDocument", true);
    await startMonitoring();
    setStatus("Início automático configurado. Salve a pasta de trabalho.", "running");
    await Office.addin.hide();
  } catch (error) {
    setStatus("Não foi possível ativar: " + (error.message || error), "error");
    console.error(error);
  }
}

async function disableAutoStart() {
  try {
    await saveSetting("ControleMotoristasAutoStart", false);
    await saveSetting("Office.AutoShowTaskpaneWithDocument", false);
    await stopMonitoring();
    setStatus("Início automático desativado. Salve a pasta de trabalho.");
  } catch (error) {
    setStatus("Não foi possível desativar: " + (error.message || error), "error");
  }
}

async function showTaskpane() {
  await Office.addin.showAsTaskpane();
}
