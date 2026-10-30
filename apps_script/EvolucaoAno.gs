// ======================================================
// EVOLUÇÃO DO ANO — backend da página "📅 Evolução do Ano"
// Lê a planilha "_EVOLUCAO_MENSAL_DADOS" que o robô (GitHub) atualiza todo dia às 04h
// na mesma pasta dos BD_* (ID_PASTA_DASHBOARD, no Dashboard_Back.gs).
// Uma linha por mês × estado × base × embarcador.
// ======================================================
const EVO_NOME_DADOS = "_EVOLUCAO_MENSAL_DADOS";

function dashGetEvolucao() {
  try {
    const c = dashLerCachePartes_("EVO_ANO");
    if (c) return c;
    const it = DriveApp.getFolderById(ID_PASTA_DASHBOARD).getFilesByName(EVO_NOME_DADOS);
    if (!it.hasNext()) return JSON.stringify({ error: "Planilha '" + EVO_NOME_DADOS + "' não encontrada na pasta dos BDs." });
    const f = it.next();
    const sh = SpreadsheetApp.open(f).getSheets()[0];
    const v = sh.getDataRange().getValues();
    const cab = v.shift().map(String);
    const nums = ["ano", "mes", "pacotes", "no_prazo", "pacotes_base", "no_prazo_base", "entregues", "recebidos", "chegou_vencido"];
    const idx = {};
    cab.forEach((h, i) => idx[h] = i);
    const cols = ["ano", "mes", "uf", "base", "embarcador", "pacotes", "no_prazo", "pacotes_base", "no_prazo_base", "entregues", "chegou_vencido"];
    const rows = v.filter(r => r[idx.mes] !== "" && r[idx.uf] !== "").map(r => cols.map(c => {
      const x = r[idx[c]];
      return nums.indexOf(c) > -1 ? (Number(x) || 0) : String(x == null ? "" : x);
    }));
    const out = JSON.stringify({
      cols: cols, rows: rows,
      atualizado: Utilities.formatDate(f.getLastUpdated(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm"),
      destaques: EMB_CONFIG.DESTAQUES
    });
    dashGravarCachePartes_("EVO_ANO", out, 1800);
    return out;
  } catch (e) {
    return JSON.stringify({ error: "Falha ao ler a evolução: " + e.message });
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
