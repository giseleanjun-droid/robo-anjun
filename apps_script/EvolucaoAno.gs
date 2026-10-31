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
  HUBS: ["mes", "uf", "hub", "pacotes", "no_prazo", "chegou_vencido"]
};
const EVO_TEXTO = ["uf", "base", "embarcador", "cidade", "motivo", "entregador", "hub"];   // vão como índice de um dicionário (JSON menor)

function dashGetEvolucao(aba) {
  aba = EVO_ABAS[aba] ? aba : "MENSAL";
  try {
    const chave = "EVO3_" + aba;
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
        const s = String(x == null || x === "" ? "N/D" : x);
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
