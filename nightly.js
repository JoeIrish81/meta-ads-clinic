// Job notturno (provvisorio): chiamato da /api/cron/run.
// TODO: definire quali account/report analizzare e dove inviare i risultati.
export async function runNightly(runDiagnosis) {
  console.log("[nightly] job notturno non ancora configurato: nessuna analisi eseguita.");
  return { status: "non configurato", analizzati: 0, ts: new Date().toISOString() };
}
