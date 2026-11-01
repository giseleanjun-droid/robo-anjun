// ======================================================
// EVOLUÇÃO DO ANO — backend da página "📅 Evolução do Ano"
// Lê a planilha "_EVOLUCAO_MENSAL_DADOS" que o robô (GitHub) atualiza todo dia às 04h
// na mesma pasta dos BD_* (ID_PASTA_DASHBOARD, no Dashboard_Back.gs). Abas:
//   MENSAL      mês × estado × base × embarcador
//   DIARIO      mês × estado × base × dia
//   CIDADES     mês × estado × base × cidade
//   OCORRENCIAS mês × estado × base × motivo
//   DIARIO_EMB  mês × estado × dia × embarcador
//   MOTORISTAS  mês × estado × base × entregador
//   HUBS        mês × estado × HUB de trânsito
//   CAUSAS      mês × estado × base × causa da falha (mesma numeração do dashCausa_)
//   PERDAS      mês × estado × base × tipo × motorista (planilhas "N. Perdas_Mês")
//   PERDAS_ONDE mês × estado × base × último ponto e rastreio das perdas sem motorista
//   PERDAS_DET  pacote a pacote dos últimos meses (a página pede só a base e o mês escolhidos)
// A página pede uma aba por vez (em paralelo), cada uma com seu cache.
// Os meses fechados vêm dos BD_<UF> das pastas "1. Janeiro"...: trocou lá, o robô refaz o mês.
// ======================================================
const EVO_NOME_DADOS = "_EVOLUCAO_MENSAL_DADOS";
const EVO_ABAS = {
  MENSAL: ["mes", "uf", "base", "embarcador", "pacotes", "no_prazo", "pacotes_base", "no_prazo_base", "entregues", "recebidos", "chegou_vencido"],
  DIARIO: ["mes", "uf", "base", "dia", "pacotes", "no_prazo", "pacotes_base", "no_prazo_base", "chegou_vencido", "nao_entregue", "ocorrencias", "recebidos", "entregues"],
  CIDADES: ["mes", "uf", "base", "cidade", "pacotes", "no_prazo", "pacotes_base", "no_prazo_base", "chegou_vencido", "entregues", "recebidos", "nao_entregue"],
  OCORRENCIAS: ["mes", "uf", "base", "motivo", "pacotes"],
  DIARIO_EMB: ["mes", "uf", "dia", "embarcador", "pacotes", "no_prazo", "chegou_vencido"],
  MOTORISTAS: ["mes", "uf", "base", "entregador", "pacotes", "no_prazo", "entregues", "chegou_vencido", "nao_entregue"],
  HUBS: ["mes", "uf", "hub", "pacotes", "no_prazo", "chegou_vencido"],
  CAUSAS: ["mes", "uf", "base", "causa", "pacotes"],
  PERDAS: ["mes", "uf", "base", "tipo", "motorista", "qtd", "valor"],
  PERDAS_ONDE: ["mes", "uf", "base", "ponto", "rastreio", "qtd", "valor"]
};
const EVO_TEXTO = ["uf", "base", "embarcador", "cidade", "motivo", "entregador", "hub", "tipo", "motorista", "ponto", "rastreio"];   // vão como índice de um dicionário (JSON menor)

// Siglas novas dos HUBs (comunicado da Expansão de Rede): a antiga e a nova viram um histórico só
const EVO_SIGLA_HUB = {
  "AL-Z-H001": "AL-57", "AM-W-H001": "AM-60", "BA-W-H001": "BA-44", "BA-W-H002": "BA-45", "CE-W-H001": "CE-61", "CE-W-H003": "CE-63",
  "DF-W-H001": "DF-71", "ES-W-H001": "ES-29", "GO-W-H001": "GO-74", "MA-W-H001": "MA-65",
  "MG-W-H001": "MG-32", "MG-Z-H002": "MG-35", "MG-Z-H003": "MG-38", "MG-Z-H004": "MG-39", "MG-Z-H005": "MG-36", "MG-Z-H006": "MG-37",
  "MS-W-H001": "MS-79", "MT-W-H001": "MT-78", "PA-W-H001": "PA-67", "PA-W-H002": "PA-69", "PA-Z-H001": "PA-68",
  "PB-Z-H001": "PB-58", "PE-W-H001": "PE-54", "PI-W-H001": "PI-64", "PI-Z-H001": "PI-66",
  "PR-W-H001": "PR-83", "PR-W-H002": "PR-87", "PR-Z-H008": "PR-85", "RJ-W-H001": "RJ-25", "RJ-Z-H001": "RJ-28", "RN-W-H001": "RN-59",
  "RS-W-H001": "RS-90", "RS-W-H003": "RS-99", "RS-W-H004": "RS-97", "SC-W-H001": "SC-88", "SC-Z-H001": "SC-89", "SE-Z-H001": "SE-49",
  "SP-RR-001": "SP-12", "SP-RR-002": "SP-13", "SP-R-TFK001": "SP-10", "SP-Z-H002": "SP-14", "SP-Z-H004": "SP-17", "SP-Z-H005": "SP-15", "SP-Z-H006": "SP-11",
  "TO-W-H002": "TO-77"
};

function dashGetEvolucao(aba) {
  aba = EVO_ABAS[aba] ? aba : "MENSAL";
  try {
    const chave = "EVO5_" + aba;
    const c = dashLerCachePartes_(chave);
    if (c) return c;
    const it = DriveApp.getFolderById(ID_PASTA_DASHBOARD).getFilesByName(EVO_NOME_DADOS);
    if (!it.hasNext()) return JSON.stringify({ error: "Planilha '" + EVO_NOME_DADOS + "' não encontrada na pasta dos BDs." });
    const f = it.next();
    const ss = SpreadsheetApp.open(f);
    const out = {
      aba: aba, cols: EVO_ABAS[aba], rows: [], dic: {},
      atualizado: Utilities.formatDate(f.getLastUpdated(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm"),
      destaques: EMB_CONFIG.DESTAQUES
    };
    const sh = ss.getSheetByName(aba) || (aba === "MENSAL" ? ss.getSheets()[0] : null);
    if (sh && sh.getLastRow() >= 2) {
      const v = sh.getDataRange().getValues();
      const idx = {};
      v.shift().map(String).forEach((h, i) => idx[h] = i);
      const cols = EVO_ABAS[aba].filter(c => idx[c] != null);
      const dic = {};
      out.rows = v.filter(r => r[idx.mes] !== "" && r[idx.uf] !== "").map(r => cols.map(c => {
        const x = r[idx[c]];
        if (EVO_TEXTO.indexOf(c) < 0) return Number(x) || 0;
        let s = String(x == null || x === "" ? "N/D" : x);
        if ((c === "base" || c === "hub" || c === "ponto") && EVO_SIGLA_HUB[s]) s = EVO_SIGLA_HUB[s];
        const d = dic[c] || (dic[c] = { l: [], m: {} });
        if (!Object.prototype.hasOwnProperty.call(d.m, s)) { d.m[s] = d.l.length; d.l.push(s); }
        return d.m[s];
      }));
      out.cols = cols;
      Object.keys(dic).forEach(k => out.dic[k] = dic[k].l);
    }
    const txt = JSON.stringify(out);
    dashGravarCachePartes_(chave, txt, 1800);
    return txt;
  } catch (e) {
    return JSON.stringify({ error: "Falha ao ler a evolução (" + aba + "): " + e.message });
  }
}

// Pacotes com perda de uma base no mês (Fechamento.html)
function dashGetPerdasDet(base, mes) {
  try {
    const chave = "EVO5_DET_" + base + "_" + mes;
    const c = dashLerCachePartes_(chave);
    if (c) return c;
    const it = DriveApp.getFolderById(ID_PASTA_DASHBOARD).getFilesByName(EVO_NOME_DADOS);
    if (!it.hasNext()) return JSON.stringify({ error: "Planilha '" + EVO_NOME_DADOS + "' não encontrada na pasta dos BDs." });
    const sh = SpreadsheetApp.open(it.next()).getSheetByName("PERDAS_DET");
    const rows = [];
    if (sh && sh.getLastRow() >= 2) {
      const v = sh.getDataRange().getValues(), h = v.shift().map(String), ix = {};
      h.forEach((n, i) => ix[n] = i);
      const data = x => x instanceof Date ? Utilities.formatDate(x, Session.getScriptTimeZone(), "yyyy-MM-dd") : String(x);
      v.forEach(r => { if ((EVO_SIGLA_HUB[r[ix.base]] || r[ix.base]) === base && Number(r[ix.mes]) === Number(mes))
        rows.push({ data: data(r[ix.data]), waybill: String(r[ix.waybill]), tipo: String(r[ix.tipo]), motorista: String(r[ix.motorista]), valor: Number(r[ix.valor]) || 0, ultimo_rastreio: String(r[ix.ultimo_rastreio]) }); });
    }
    const txt = JSON.stringify({ rows: rows });
    dashGravarCachePartes_(chave, txt, 1800);
    return txt;
  } catch (e) {
    return JSON.stringify({ error: "Falha ao ler os pacotes com perda: " + e.message });
  }
}

// CacheService aceita até 100 KB por chave: guarda em pedaços.
function dashGravarCachePartes_(chave, txt, seg) {
  try {
    const cache = CacheService.getScriptCache(), n = Math.ceil(txt.length / 90000), m = {};
    for (let i = 0; i < n; i++) m[chave + "_" + i] = txt.substring(i * 90000, (i + 1) * 90000);
    m[chave + "_n"] = String(n);
    cache.putAll(m, seg);
  } catch (e) {}
}
function dashLerCachePartes_(chave) {
  try {
    const cache = CacheService.getScriptCache(), n = Number(cache.get(chave + "_n") || 0);
    if (!n) return null;
    const keys = []; for (let i = 0; i < n; i++) keys.push(chave + "_" + i);
    const g = cache.getAll(keys);
    if (keys.some(k => g[k] == null)) return null;
    return keys.map(k => g[k]).join("");
  } catch (e) { return null; }
}
