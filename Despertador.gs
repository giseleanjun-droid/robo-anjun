// ======================================================
// DESPERTADOR DO ROBO ANJUN (GitHub Actions)
// ------------------------------------------------------
// O agendador gratis do GitHub atrasa horas (ou pula). Aqui o Google confere o relogio A CADA 5 MIN e manda
// o GitHub rodar o robo na hora certa (30/11: repositorio publico = minutos ilimitados, todas as rodadas completas):
//   04h17 ................... rodada completa + foto do dia (o boletim da manha sai as 08h47 pelo robo do WhatsApp)
//   14h18 · 19h11 · 23h23 ... rodada completa + EVOLUCAO DO DIA no WhatsApp de cada base
//                             (SLA de hoje, atrasados e backlog em aberto: quanto subiu/caiu desde a rodada anterior e desde 04h17)
//   depois de cada rodada ... grava as planilhas das bases (SLA + BACKLOG)
//   21h todo dia ............ vigia da sessao do SRM (so manda e-mail se a sessao caiu ou vence em 48h)
//   08h20 e 20h20 ........... aviso no WhatsApp (grupo de teste) quando o login do SRM ou do Express vence em 48h
//   dia 1o as 11h02 ......... fechamento do mes passado: mensagem + PDF no grupo de cada base
//   a cada 30 min ........... pre-alerta de carga do GO-74 (robo do WhatsApp)
// Horarios "quebrados" (04h17 em vez de 04h00) de proposito: na hora cheia o GitHub/SRM falham mais.
//
// Trava contra duplicado: antes de disparar, pergunta ao GitHub se a rodada ja foi disparada (vale mesmo que
// exista outra copia do Despertador em outro projeto). O WhatsApp tambem trava: a mesma rodada nao sai 2 vezes.
//
// Instalar (uma vez):
//   1. Cole este arquivo num projeto do Apps Script (ex.: o do SLA GO): + > Script > "Despertador".
//   2. Menu Configuracoes do projeto (engrenagem) > Propriedades do script > Adicionar:
//        GITHUB_TOKEN = (o token do GitHub, com Actions nos repositorios robo-anjun e robo-whatsapp)
//   3. Selecione a funcao "despertadorInstalar" e clique em Executar (autorize na 1a vez).
//   4. Teste: execute "despertadorTestar" (dispara so o Backlog de AC).
// ======================================================
const DESP_REPO = "giseleanjun-droid/robo-anjun";
const DESP_WORKFLOW = "robo-anjun.yml";
const DESP_REPO_WPP = "giseleanjun-droid/robo-whatsapp";   // repositorio publico do robo do WhatsApp
const DESP_TZ = "America/Sao_Paulo";
// [rodada, horario]. A 1a e a da manha (foto do dia, sem mensagem de evolucao).
const DESP_RODADAS = [["04h17", "04:17"], ["14h18", "14:18"], ["19h11", "19:11"], ["23h23", "23:23"]];
const DESP_JANELA_MIN = 40;      // se o Google atrasar, ainda dispara ate 40 min depois do horario
const DESP_ESPERA_MAX_H = 5;     // desiste de esperar a rodada terminar depois de 5 h
// horarios fixos que nao dependem de rodada: [chave, horario, so no dia 1o do mes?]
const DESP_AVISOS = [["senhas-manha", "08:20", false], ["senhas-noite", "20:20", false], ["fechamento", "11:02", true]];

function despertadorInstalar() {
  despertadorRemover();
  ScriptApp.newTrigger("despertadorRelogio").timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger("despertadorVigia").timeBased().atHour(21).everyDays(1).inTimezone(DESP_TZ).create();
  // pre-alerta de carga do GO-74 (le o _EXPEDICAO_AGORA.json que o Painel HUB escreve a cada 30 min e manda
  // no WhatsApp de cada base): o robo do WhatsApp so manda quando tem caminhao novo desde a ultima checagem.
  ScriptApp.newTrigger("despertadorExpedAgora").timeBased().everyMinutes(30).inTimezone(DESP_TZ).create();
  Logger.log("Despertador instalado: relogio a cada 5 min (rodadas " + DESP_RODADAS.map(function (r) { return r[1]; }).join(", ") +
             ") · 21h vigia da sessao do SRM · pre-alerta de carga a cada 30 min.");
}

function despertadorRemover() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction().indexOf("despertador") === 0) ScriptApp.deleteTrigger(t);
  });
}

// ------------------------------------------------------------------ relogio (a cada 5 min)
function despertadorRelogio() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const agora = new Date();
    const dia = Utilities.formatDate(agora, DESP_TZ, "yyyy-MM-dd");
    const hm = Utilities.formatDate(agora, DESP_TZ, "HH:mm");
    const minAgora = Number(hm.substring(0, 2)) * 60 + Number(hm.substring(3, 5));
    const p = PropertiesService.getScriptProperties();
    // 1) hora de alguma rodada?
    DESP_RODADAS.forEach(function (r) {
      const minR = Number(r[1].substring(0, 2)) * 60 + Number(r[1].substring(3, 5));
      const chave = "R_" + dia + "_" + r[0];
      if (minAgora < minR || minAgora > minR + DESP_JANELA_MIN || p.getProperty(chave)) return;
      p.setProperty(chave, "1");
      if (despertadorJaRodou_(DESP_WORKFLOW, 0.75)) { Logger.log("Rodada " + r[0] + " ja disparada (outra copia?)."); return; }
      try {
        despertadorDisparar_("SLA BACKLOG", "", null, null, null, r[0]);
        p.setProperty("P_" + dia + "_" + r[0], JSON.stringify({ rodada: r[0], dia: dia, desde: agora.toISOString() }));
      } catch (e) {
        p.deleteProperty(chave);   // o GitHub recusou: tenta de novo no proximo minuto 5 (dentro da janela)
        Logger.log("Rodada " + r[0] + " nao disparada: " + e.message);
      }
    });
    // 1b) avisos de hora marcada (login a vencer, fechamento do mes)
    DESP_AVISOS.forEach(function (a) {
      const minA = Number(a[1].substring(0, 2)) * 60 + Number(a[1].substring(3, 5));
      const chave = "A_" + dia + "_" + a[0];
      if ((a[2] && dia.substring(8, 10) !== "01") || minAgora < minA || minAgora > minA + DESP_JANELA_MIN || p.getProperty(chave)) return;
      p.setProperty(chave, "1");
      try {
        if (a[0] === "fechamento") {
          const ant = new Date(Number(dia.substring(0, 4)), Number(dia.substring(5, 7)) - 2, 1);
          const mes = ant.getFullYear() + "-" + String(ant.getMonth() + 1).padStart(2, "0");
          despertadorDisparar_(null, null, "whatsapp.yml", DESP_REPO_WPP, { modo: "fechamento", turno: mes, automatico: "sim" });
        } else {
          despertadorDisparar_(null, null, "whatsapp.yml", DESP_REPO_WPP, { modo: "senhas", turno: dia + "-" + a[0], automatico: "sim" });
        }
      } catch (e) { p.deleteProperty(chave); Logger.log("Aviso " + a[0] + " nao disparado: " + e.message); }
    });
    // 2) alguma rodada disparada terminou? -> planilhas das bases + evolucao no WhatsApp
    Object.keys(p.getProperties()).filter(function (k) { return k.indexOf("P_") === 0; }).forEach(function (k) {
      const pend = JSON.parse(p.getProperty(k));
      const run = despertadorRodadaDesde_(pend.desde);
      const velho = Date.now() - new Date(pend.desde).getTime() > DESP_ESPERA_MAX_H * 3600000;
      if (!run || run.status !== "completed") {
        if (velho) { p.deleteProperty(k); Logger.log("Rodada " + pend.rodada + " nao terminou em " + DESP_ESPERA_MAX_H + " h: desisti."); }
        return;
      }
      p.deleteProperty(k);
      if (run.conclusion !== "success") { Logger.log("Rodada " + pend.rodada + " terminou com " + run.conclusion + ": sem mensagem."); return; }
      despertadorDisparar_(null, null, "bases.yml", DESP_REPO_WPP, {});
      if (pend.rodada !== DESP_RODADAS[0][0]) {
        const ddmm = pend.dia.substring(8, 10) + "-" + pend.dia.substring(5, 7);
        despertadorDisparar_(null, null, "whatsapp.yml", DESP_REPO_WPP, { modo: "evolucao", turno: pend.rodada + "_" + ddmm, automatico: "sim" });
      }
    });
    // limpeza das marcas de dias antigos
    Object.keys(p.getProperties()).forEach(function (k) {
      if ((k.indexOf("R_") === 0 || k.indexOf("A_") === 0) && k.substring(2, 12) < dia) p.deleteProperty(k);
    });
  } finally {
    lock.releaseLock();
  }
}

// 1a execucao do robo-anjun criada depois de "desde" (a que este Despertador disparou)
function despertadorRodadaDesde_(desde) {
  const token = PropertiesService.getScriptProperties().getProperty("GITHUB_TOKEN");
  const d = new Date(new Date(desde).getTime() - 60000).toISOString().substring(0, 19) + "Z";
  const r = UrlFetchApp.fetch("https://api.github.com/repos/" + DESP_REPO + "/actions/workflows/" + DESP_WORKFLOW +
    "/runs?per_page=10&event=workflow_dispatch&created=%3E%3D" + d, {
    headers: { Authorization: "Bearer " + token, Accept: "application/vnd.github+json" }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return null;
  const runs = JSON.parse(r.getContentText()).workflow_runs || [];
  runs.sort(function (a, b) { return a.created_at < b.created_at ? -1 : 1; });
  return runs[0] || null;
}

function despertadorVigia() { if (!despertadorJaRodou_("vigia.yml", 6)) despertadorDisparar_("", "", "vigia.yml"); }
function despertadorTestar()    { despertadorDisparar_("BACKLOG", "AC"); }
// gatilhos antigos (se ainda existirem em outra copia, nao fazem nada)
function despertadorCompleto()  { }
function despertadorBacklog14() { }
function despertadorBacklog19() { }

// true se o workflow ja foi disparado nas ultimas `horas` (qualquer copia do Despertador, ou a mao pelo GitHub)
function despertadorJaRodou_(workflow, horas) {
  const token = PropertiesService.getScriptProperties().getProperty("GITHUB_TOKEN");
  if (!token) return false;
  const desde = new Date(Date.now() - horas * 3600000).toISOString().substring(0, 19) + "Z";
  try {
    const r = UrlFetchApp.fetch("https://api.github.com/repos/" + DESP_REPO + "/actions/workflows/" + workflow +
      "/runs?per_page=5&created=%3E%3D" + desde, {
      headers: { Authorization: "Bearer " + token, Accept: "application/vnd.github+json" }, muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return false;          // se nao conseguir consultar, dispara (melhor 2x que nenhuma)
    const n = JSON.parse(r.getContentText()).total_count || 0;
    if (n) Logger.log("Nao disparado: " + workflow + " ja tem " + n + " rodada(s) nas ultimas " + horas + "h (outra copia do Despertador?).");
    return n > 0;
  } catch (e) { return false; }
}

// Pre-alerta de carga do GO-74: dispara o robo do WhatsApp em modo "expedicao", turno "agora" (sem trava de
// dia/turno - o proprio robo so manda mensagem quando o Painel HUB registrou caminhao novo desde a ultima
// checagem; se nao tiver novidade, sai sem fazer nada, entao chamar isto a cada 30 min e inofensivo).
function despertadorExpedAgora() {
  despertadorDisparar_(null, null, "whatsapp.yml", DESP_REPO_WPP, { modo: "expedicao", turno: "agora" });
}

function despertadorDisparar_(tipos, estados, workflow, repo, inputsExtra, rodada) {
  const token = PropertiesService.getScriptProperties().getProperty("GITHUB_TOKEN");
  if (!token) throw new Error("Falta a propriedade GITHUB_TOKEN (Configuracoes do projeto > Propriedades do script).");
  const inputs = inputsExtra ? Object.assign({}, inputsExtra) : (workflow ? {} : { tipos: tipos });
  if (estados) inputs.estados = estados;
  if (rodada) inputs.rodada = rodada;
  const r = UrlFetchApp.fetch(
    "https://api.github.com/repos/" + (repo || DESP_REPO) + "/actions/workflows/" + (workflow || DESP_WORKFLOW) + "/dispatches", {
      method: "post",
      contentType: "application/json",
      headers: { Authorization: "Bearer " + token, Accept: "application/vnd.github+json" },
      payload: JSON.stringify({ ref: "main", inputs: inputs }),
      muteHttpExceptions: true
    });
  const ok = r.getResponseCode() === 204;
  Logger.log((ok ? "OK" : "ERRO " + r.getResponseCode()) + " - robo disparado: " + (workflow || tipos) + (rodada ? " rodada " + rodada : "") +
             (estados ? " (" + estados + ")" : "") + (inputsExtra ? " " + JSON.stringify(inputsExtra) : ""));
  if (!ok) throw new Error("GitHub respondeu " + r.getResponseCode() + ": " + r.getContentText().substring(0, 300));
}
