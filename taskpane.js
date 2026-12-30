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

// Estrutura atual das abas Entrada NF e Saída NF:
// I = Status | J = Confirmação Entrou | K = Confirmação Finalizado
// L:P = CNH, Motorista, Placa, Reboque, Empresa
const STATUS_COLUMN = "I";
const ENTERED_MARKER_COLUMN = "J";
const FINISHED_MARKER_COLUMN = "K";
const DRIVER_FIRST_COLUMN_NUMBER = 12; // L
const DRIVER_LAST_COLUMN_NUMBER = 16;  // P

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
    setStatus("Monitoramento ativo nas duas abas. Registros de entrada, saída e banco de motoristas habilitados.", "running");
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
  pendingChanges.push({
    sheetName,
    address: eventArgs && eventArgs.address ? eventArgs.address : ""
  });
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
          const statuses = sheet.getRange(`${STATUS_COLUMN}${FIRST_DATA_ROW}:${STATUS_COLUMN}${LAST_DATA_ROW}`);
          const enteredMarkers = sheet.getRange(`${ENTERED_MARKER_COLUMN}${FIRST_DATA_ROW}:${ENTERED_MARKER_COLUMN}${LAST_DATA_ROW}`);
          const finishedMarkers = sheet.getRange(`${FINISHED_MARKER_COLUMN}${FIRST_DATA_ROW}:${FINISHED_MARKER_COLUMN}${LAST_DATA_ROW}`);
          const triggerValues = sheet.getRange(`G${FIRST_DATA_ROW}:L${LAST_DATA_ROW}`);
          const timestampValues = sheet.getRange(`A${FIRST_DATA_ROW}:F${LAST_DATA_ROW}`);

          statuses.load("values");
          enteredMarkers.load("values");
          finishedMarkers.load("values");
          triggerValues.load("values");
          timestampValues.load("values");
          await context.sync();

          for (let i = 0; i < statuses.values.length; i++) {
            const status = String(statuses.values[i][0] ?? "").trim().toLocaleLowerCase("pt-BR");
            const enteredMarker = String(enteredMarkers.values[i][0] ?? "").trim();
            const finishedMarker = String(finishedMarkers.values[i][0] ?? "").trim();
            const row = i + FIRST_DATA_ROW;

            if (status === "entrou" && enteredMarker === "") {
              sheet.getRange(`${ENTERED_MARKER_COLUMN}${row}`).values = [["X"]];
            }

            if (status === "finalizado" && finishedMarker === "") {
              sheet.getRange(`${FINISHED_MARKER_COLUMN}${row}`).values = [["X"]];
            }

            // Registros permanentes de data e hora: só preenche células ainda vazias.
            // triggerValues começa em G: [0]=G, [1]=H, [5]=L.
            const gValue = String(triggerValues.values[i][0] ?? "").trim().toLocaleUpperCase("pt-BR");
            const hValue = String(triggerValues.values[i][1] ?? "").trim().toLocaleUpperCase("pt-BR");
            const lValue = triggerValues.values[i][5];
            const currentTimestamps = timestampValues.values[i];
            const now = new Date();
            const dateSerial = (Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) / 86400000) + 25569;
            const timeSerial = ((now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds()) / 86400);

            if (lValue !== null && lValue !== undefined && String(lValue).trim() !== "") {
              if (currentTimestamps[0] === null || currentTimestamps[0] === "") {
                const dateCell = sheet.getRange(`A${row}`);
                dateCell.values = [[dateSerial]];
                dateCell.numberFormat = [["dd/mm/yyyy"]];
              }
              if (currentTimestamps[1] === null || currentTimestamps[1] === "") {
                const timeCell = sheet.getRange(`B${row}`);
                timeCell.values = [[timeSerial]];
                timeCell.numberFormat = [["hh:mm:ss"]];
              }
            }

            if (gValue === "SIM") {
              if (currentTimestamps[2] === null || currentTimestamps[2] === "") {
                const dateCell = sheet.getRange(`C${row}`);
                dateCell.values = [[dateSerial]];
                dateCell.numberFormat = [["dd/mm/yyyy"]];
              }
              if (currentTimestamps[3] === null || currentTimestamps[3] === "") {
                const timeCell = sheet.getRange(`D${row}`);
                timeCell.values = [[timeSerial]];
                timeCell.numberFormat = [["hh:mm:ss"]];
              }
            }

            if (hValue === "SIM") {
              if (currentTimestamps[4] === null || currentTimestamps[4] === "") {
                const dateCell = sheet.getRange(`E${row}`);
                dateCell.values = [[dateSerial]];
                dateCell.numberFormat = [["dd/mm/yyyy"]];
              }
              if (currentTimestamps[5] === null || currentTimestamps[5] === "") {
                const timeCell = sheet.getRange(`F${row}`);
                timeCell.values = [[timeSerial]];
                timeCell.numberFormat = [["hh:mm:ss"]];
              }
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
  if (!matches.length) {
    return {
      firstRow: FIRST_DATA_ROW,
      lastRow: LAST_DATA_ROW,
      firstCol: 1,
      lastCol: 16384
    };
  }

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
      const dataRange = sheet.getRange(`L${FIRST_DATA_ROW}:P${LAST_DATA_ROW}`);
      dataRange.load("values");
      sheets.set(name, { sheet, dataRange });
    }
    await context.sync();

    const records = new Map();
    let nextBankRow = BANK_FIRST_DATA_ROW;

    for (let i = 0; i < bankRange.values.length; i++) {
      const bankRow = bankRange.values[i];
      const key = normalizeCnh(bankRow[0]);
      if (key) {
        // Se houver duplicidade antiga no banco, preserva o primeiro registro encontrado.
        if (!records.has(key)) {
          records.set(key, {
            row: BANK_FIRST_DATA_ROW + i,
            values: bankRow.slice(0, 5)
          });
        }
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

      // Sem eventos pendentes (início do monitoramento): confere todas as linhas.
      if (changes.length === 0) {
        for (let row = FIRST_DATA_ROW; row <= LAST_DATA_ROW; row++) rowsToProcess.add(row);
      } else {
        for (const range of rowRanges) {
          if (range.lastRow < range.firstRow ||
              range.lastCol < DRIVER_FIRST_COLUMN_NUMBER ||
              range.firstCol > DRIVER_LAST_COLUMN_NUMBER) continue;

          for (let row = range.firstRow; row <= range.lastRow; row++) {
            rowsToProcess.add(row);
            const prior = columnRanges.get(row);
            if (prior) {
              prior.firstCol = Math.min(prior.firstCol, range.firstCol);
              prior.lastCol = Math.max(prior.lastCol, range.lastCol);
            } else {
              columnRanges.set(row, { firstCol: range.firstCol, lastCol: range.lastCol });
            }
          }
        }
      }

      for (const row of rowsToProcess) {
        const values = dataRange.values[row - FIRST_DATA_ROW];
        if (!values) continue;

        const cnh = normalizeCnh(values[0]);
        if (!cnh) continue;

        const record = records.get(cnh);
        const changed = columnRanges.get(row);
        const changedCnh = !!changed && changed.firstCol <= DRIVER_FIRST_COLUMN_NUMBER && changed.lastCol >= DRIVER_FIRST_COLUMN_NUMBER;
        const changedDetails = !!changed && changed.lastCol >= DRIVER_FIRST_COLUMN_NUMBER + 1 && changed.firstCol <= DRIVER_LAST_COLUMN_NUMBER;
        const details = values.slice(1, 5).map(cellText);
        const complete = details.every(value => value !== "");

        if (!changed) {
          if (record && details.every(value => value === "")) {
            sheet.getRange(`M${row}:P${row}`).values = [record.values.slice(1, 5)];
          } else if (!record && complete) {
            // Também registra uma linha nova completa que já estava preenchida ao iniciar.
            const newRecord = values.slice(0, 5);
            if (nextBankRow > BANK_LAST_DATA_ROW) {
              throw new Error("O Banco de Motoristas atingiu o limite de 5.000 linhas. Amplie o intervalo no suplemento.");
            }
            bank.getRange(`A${nextBankRow}:E${nextBankRow}`).values = [newRecord];
            records.set(cnh, { row: nextBankRow, values: newRecord });
            nextBankRow++;
          }
          continue;
        }

        if (changedCnh && record) {
          // Ao informar uma CNH já cadastrada, os dados oficiais do banco prevalecem.
          sheet.getRange(`M${row}:P${row}`).values = [record.values.slice(1, 5)];
          continue;
        }

        if (changedCnh && !record && !changedDetails) {
          // Evita que os dados do motorista anterior permaneçam associados à nova CNH.
          sheet.getRange(`M${row}:P${row}`).clear(Excel.ClearApplyTo.contents);
          continue;
        }

        if (complete && (changedDetails || (changedCnh && !record))) {
          const newRecord = values.slice(0, 5);
          if (record) {
            // Atualiza os dados existentes quando o usuário corrige M:P.
            bank.getRange(`A${record.row}:E${record.row}`).values = [newRecord];
            record.values = newRecord;
          } else {
            if (nextBankRow > BANK_LAST_DATA_ROW) {
              throw new Error("O Banco de Motoristas atingiu o limite de 5.000 linhas. Amplie o intervalo no suplemento.");
            }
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
