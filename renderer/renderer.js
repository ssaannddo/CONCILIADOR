const $ = (id) => document.getElementById(id);

let state = {
  satPath: null,
  saePath: null,
  mes: null,
  outPath: null,
  lastOut: null
};

function hideStartupGate() {
  const gate = $("startupGate");
  const app = document.querySelector(".app");
  if (gate) gate.classList.add("hidden");
  if (app) app.classList.remove("app-hidden");
}

function setStatus(text, kind = "muted") {
  const el = $("status");
  el.textContent = text;
  el.className = `status ${kind}`;
}

function setKPIsEmpty() {
  $("kSat").textContent = "—";
  $("kSae").textContent = "—";
  $("kOk").textContent = "—";
  $("kRev").textContent = "—";
  $("kNoSat").textContent = "—";
  $("kNoSae").textContent = "—";
}

function refresh() {
  $("satPath").textContent = state.satPath || "No seleccionado";
  $("saePath").textContent = state.saePath || "No seleccionado";
  $("outPath").textContent = state.outPath || "No seleccionado";

  const ready = !!(state.satPath && state.saePath && state.mes && state.outPath);
  $("btnRun").disabled = !ready;

  $("btnOpenFile").disabled = !state.lastOut;
  $("btnOpenFolder").disabled = !state.lastOut;

  $("lastOut").textContent = state.lastOut || "—";
}

$("btnSat").addEventListener("click", async () => {
  const p = await window.api.pickFile({
    title: "Selecciona archivo SAT (xlsx)",
    filters: [{ name: "SAT", extensions: ["xlsx"] }]
  });
  if (p) state.satPath = p;
  refresh();
});

$("btnSae").addEventListener("click", async () => {
  const p = await window.api.pickFile({
    title: "Selecciona archivo SAE (xls/xlsx)",
    filters: [{ name: "SAE", extensions: ["xls", "xlsx"] }]
  });
  if (p) state.saePath = p;
  refresh();
});

$("mes").addEventListener("change", (e) => {
  // input month -> "YYYY-MM"
  state.mes = e.target.value || null;
  refresh();
});

$("btnOut").addEventListener("click", async () => {
  const defaultName = state.mes ? `CONCILIACION_${state.mes}.xlsx` : "CONCILIACION.xlsx";
  const p = await window.api.pickSave({ defaultPath: defaultName });
  if (p) state.outPath = p;
  refresh();
});

$("btnRun").addEventListener("click", async () => {
  try {
    setStatus("Procesando…", "muted");
    $("btnRun").disabled = true;
    setKPIsEmpty();

    const resp = await window.api.run({
      satPath: state.satPath,
      saePath: state.saePath,
      mes: state.mes,
      outPath: state.outPath
    });

    // Nuevo contrato: { ok, result?, error? }
    if (!resp || resp.ok !== true) {
      throw new Error(resp?.error || "Error desconocido al ejecutar conciliación.");
    }

    const res = resp.result || {};

    // outPath: preferimos lo que regresa el core; si no, el solicitado
    state.lastOut = res.outPath || state.outPath;

    // KPIs (si tu core los regresa)
    const c = res.counts || {};
    $("kSat").textContent = c.rfc_sat ?? "—";
    $("kSae").textContent = c.rfc_sae ?? "—";
    $("kOk").textContent = c.ok ?? "—";
    $("kRev").textContent = c.revisar ?? "—";
    $("kNoSat").textContent = c.no_en_sat ?? "—";
    $("kNoSae").textContent = c.no_en_sae ?? "—";

    setStatus("Listo. Archivo generado.", "muted");
    refresh();
  } catch (err) {
    setStatus(`Error: ${err?.message || err}`, "muted");
    $("btnRun").disabled = false;
    refresh();
  }
});

$("btnOpenFile").addEventListener("click", async () => {
  if (!state.lastOut) return;
  await window.api.openPath({ path: state.lastOut, mode: "file" });
});

$("btnOpenFolder").addEventListener("click", async () => {
  if (!state.lastOut) return;
  await window.api.openPath({ path: state.lastOut, mode: "folder" });
});

$("btnContinue").addEventListener("click", () => {
  hideStartupGate();
});

document.addEventListener("DOMContentLoaded", () => {
  const app = document.querySelector(".app");
  if (app) app.classList.add("app-hidden");
});

refresh();
