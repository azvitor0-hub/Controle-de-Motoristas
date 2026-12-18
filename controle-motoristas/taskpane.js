/* global Office, Excel */
let monitoring = false;
let busy = false;
let changedHandlerRegistered = false;

Office.onReady(async () => {
  Office.actions.associate("startMonitoring", startMonitoring);
  Office.actions.associate("stopMonitoring", stopMonitoring);
  Office.actions.associate("showTaskpane", showTaskpane);

  document.getElementById("start").addEventListener("click", startMonitoring);
  document.getElementById("stop").addEventListener("click", stopMonitoring);
  document.getElementById("enableAuto").addEventListener("click", enableAutoStart);
  document.getElementById("disableAuto").addEventListener("click", disableAutoStart);

  setStatus("Suplemento conectado. Monitoramento desligado.");

  // Se o usuário já habilitou o início automático nesta pasta de trabalho,
  // o Excel abre o painel ao abrir o arquivo; registramos o evento e o ocultamos.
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
    setStatus("Monitoramento já está ativo.", "running");
    return;
  }

  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem("Entrada NF");
      sheet.onChanged.add(onWorksheetChanged);
      await context.sync();
    });

    changedHandlerRegistered = true;
    monitoring = true;

    // Faz uma verificação inicial para marcar entradas que já estejam como Adentrou.
    await scanAndMark();
    setStatus("● Monitoramento ativo — painel pode ser ocultado.", "running");
  } catch (error) {
    setStatus("Não foi possível iniciar: " + (error.message || error), "error");
    console.error(error);
  }
}

async function stopMonitoring() {
  try {
    if (changedHandlerRegistered) {
      await Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem("Entrada NF");
        sheet.onChanged.remove(onWorksheetChanged);
        await context.sync();
      });
    }
  } catch (error) {
    console.warn("Falha ao remover o evento:", error);
  }

  changedHandlerRegistered = false;
  monitoring = false;
  setStatus("Monitoramento desligado.");
}

async function onWorksheetChanged(event) {
  if (!monitoring || busy) return;

  // O evento ocorre também quando a coluna I recebe o X.
  // scanAndMark só grava células I que ainda estão vazias.
  await scanAndMark();
}

async function scanAndMark() {
  if (busy) return;
  busy = true;

  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem("Entrada NF");
      const statuses = sheet.getRange("H3:H1455");
      const markers = sheet.getRange("I3:I1455");

      statuses.load("values");
      markers.load("values");
      await context.sync();

      const statusValues = statuses.values;
      const markerValues = markers.values;

      for (let i = 0; i < statusValues.length; i++) {
        const status = String(statusValues[i][0] ?? "").trim().toLowerCase();
        const marker = String(markerValues[i][0] ?? "").trim();

        if (status === "adentrou" && marker === "") {
          sheet.getRange("I" + (i + 3)).values = [["X"]];
        }
      }

      await context.sync();
    });
  } catch (error) {
    console.error("Erro ao verificar entradas:", error);
    setStatus("Erro ao verificar a planilha: " + (error.message || error), "error");
  } finally {
    busy = false;
  }
}

async function enableAutoStart() {
  try {
    Office.context.document.settings.set("ControleMotoristasAutoStart", true);
    Office.context.document.settings.set("Office.AutoShowTaskpaneWithDocument", true);
    await new Promise((resolve, reject) => {
      Office.context.document.settings.saveAsync((result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(result.error);
      });
    });

    await startMonitoring();
    setStatus("Início automático ativado. Salvando e ocultando o painel...", "running");
    // O usuário deve salvar a pasta de trabalho depois desta configuração.
    await Office.addin.hide();
  } catch (error) {
    setStatus("Não foi possível ativar o início automático: " + (error.message || error), "error");
    console.error(error);
  }
}

async function disableAutoStart() {
  try {
    Office.context.document.settings.set("ControleMotoristasAutoStart", false);
    Office.context.document.settings.set("Office.AutoShowTaskpaneWithDocument", false);
    await new Promise((resolve, reject) => {
      Office.context.document.settings.saveAsync((result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(result.error);
      });
    });
    await stopMonitoring();
    setStatus("Início automático desativado. Salve a pasta de trabalho.");
  } catch (error) {
    setStatus("Não foi possível desativar: " + (error.message || error), "error");
  }
}

async function showTaskpane() {
  await Office.addin.showAsTaskpane();
}
