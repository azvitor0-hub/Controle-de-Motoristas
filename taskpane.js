/* global Office, Excel */
let monitoring = false;
let busy = false;
let scanRequested = false;
const SHEET_NAMES = ["Entrada NF", "Saída NF"];
const registeredSheets = [];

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
        context.workbook.worksheets.getItem(name).onChanged.add(onWorksheetChanged);
      }
      await context.sync();
    });
    registeredSheets.splice(0, registeredSheets.length, ...SHEET_NAMES);
    monitoring = true;
    await scanAndMark();
    setStatus("Monitoramento ativo nas abas Entrada NF e Saída NF.", "running");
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
          context.workbook.worksheets.getItem(name).onChanged.remove(onWorksheetChanged);
        }
        await context.sync();
      });
    }
  } catch (error) {
    console.warn("Falha ao remover eventos:", error);
  }
  registeredSheets.length = 0;
  monitoring = false;
  setStatus("Monitoramento desligado nas duas abas.");
}

async function onWorksheetChanged() {
  if (monitoring) await scanAndMark();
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
      await Excel.run(async (context) => {
        for (const name of SHEET_NAMES) {
          const sheet = context.workbook.worksheets.getItem(name);
          const statuses = sheet.getRange("H3:H1455");
          const markers = sheet.getRange("I3:I1455");
          statuses.load("values");
          markers.load("values");
          await context.sync();

          for (let i = 0; i < statuses.values.length; i++) {
            const status = String(statuses.values[i][0] ?? "").trim().toLowerCase();
            const marker = String(markers.values[i][0] ?? "").trim();
            if (status === "adentrou" && marker === "") {
              sheet.getRange("I" + (i + 3)).values = [["X"]];
            }
          }
        }
        await context.sync();
      });
    } while (scanRequested);
  } catch (error) {
    console.error("Erro ao verificar as abas:", error);
    setStatus("Erro ao verificar a planilha: " + (error.message || error), "error");
  } finally {
    busy = false;
  }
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
