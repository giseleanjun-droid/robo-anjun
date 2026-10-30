// ======================================================
// DESPERTADOR DO ROBO ANJUN (GitHub Actions)
// ------------------------------------------------------
// O agendador gratis do GitHub atrasa horas (ou pula). Aqui os gatilhos do Google
// mandam o GitHub rodar o robo na hora certa:
//   04h-05h todo dia ........ rodada completa (SLA + Backlog + evolucao mensal)
//   15h-16h todo dia ........ so Backlog
//   19h-20h seg a sex ....... so Backlog
//
// Instalar (uma vez):
//   1. Cole este arquivo num projeto do Apps Script (ex.: o do SLA GO): + > Script > "Despertador".
//   2. Menu Configuracoes do projeto (engrenagem) > Propriedades do script > Adicionar:
//        GITHUB_TOKEN = (o token do GitHub que voce criou)
//   3. Selecione a funcao "despertadorInstalar" e clique em Executar (autorize na 1a vez).
//   4. Teste: execute "despertadorTestar" (dispara so o Backlog de AC).
// ======================================================
const DESP_REPO = "giseleanjun-droid/robo-anjun";
const DESP_WORKFLOW = "robo-anjun.yml";

function despertadorInstalar() {
  despertadorRemover();
  ScriptApp.newTrigger("despertadorCompleto").timeBased().atHour(4).everyDays(1).inTimezone("America/Sao_Paulo").create();
  ScriptApp.newTrigger("despertadorBacklog15").timeBased().atHour(15).everyDays(1).inTimezone("America/Sao_Paulo").create();
  ScriptApp.newTrigger("despertadorBacklog19").timeBased().atHour(19).everyDays(1).inTimezone("America/Sao_Paulo").create();
  Logger.log("Despertador instalado: 04h (completo), 15h e 19h seg-sex (backlog).");
}

function despertadorRemover() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction().indexOf("despertador") === 0) ScriptApp.deleteTrigger(t);
  });
}

function despertadorCompleto()  { despertadorDisparar_("SLA BACKLOG", ""); }
function despertadorBacklog15() { despertadorDisparar_("BACKLOG", ""); }
function despertadorBacklog19() {
  const dia = new Date().getDay();               // 0 = domingo, 6 = sabado
  if (dia >= 1 && dia <= 5) despertadorDisparar_("BACKLOG", "");
}
function despertadorTestar()    { despertadorDisparar_("BACKLOG", "AC"); }

function despertadorDisparar_(tipos, estados) {
  const token = PropertiesService.getScriptProperties().getProperty("GITHUB_TOKEN");
  if (!token) throw new Error("Falta a propriedade GITHUB_TOKEN (Configuracoes do projeto > Propriedades do script).");
  const inputs = { tipos: tipos };
  if (estados) inputs.estados = estados;
  const r = UrlFetchApp.fetch(
    "https://api.github.com/repos/" + DESP_REPO + "/actions/workflows/" + DESP_WORKFLOW + "/dispatches", {
      method: "post",
      contentType: "application/json",
      headers: { Authorization: "Bearer " + token, Accept: "application/vnd.github+json" },
      payload: JSON.stringify({ ref: "main", inputs: inputs }),
      muteHttpExceptions: true
    });
  const ok = r.getResponseCode() === 204;
  Logger.log((ok ? "OK" : "ERRO " + r.getResponseCode()) + " - robo disparado: " + tipos + (estados ? " (" + estados + ")" : ""));
  if (!ok) throw new Error("GitHub respondeu " + r.getResponseCode() + ": " + r.getContentText().substring(0, 300));
}
