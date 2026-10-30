# 📅 Evolução do Ano — como instalar (projeto do SLA GO, uns 5 minutos)

Uma página nova dentro da MESMA dashboard (mesmo link, mesmo "Somente eu"). Ela lê a planilha
`_EVOLUCAO_MENSAL_DADOS` que o robô atualiza todo dia às 04h: SLA Anjun, SLA Base, volume e
chegou vencido, mês a mês, por estado, base e embarcador.

## 1. Arquivos novos (Apps Script do "1. Gestão SLA_GO")
1. **+ → Script** com o nome `EvolucaoAno` → cole o conteúdo de `EvolucaoAno.gs`.
2. **+ → HTML** com o nome `Ano` → cole o conteúdo de `Ano.html`.

## 2. Trocar a função `doGet` (no `Dashboard_Back.gs`)
Ache o bloco que começa com `function doGet() {` (logo no início, em "WEB APP") e troque **o bloco inteiro** por este:

```javascript
function doGet(e) {
  const url = ScriptApp.getService().getUrl();
  if (e && e.parameter && e.parameter.pag === "ano") {
    const t = HtmlService.createTemplateFromFile("Ano");
    t.urlBase = url;
    return t.evaluate().setTitle("📅 Evolução do Ano")
      .addMetaTag("viewport", "width=device-width, initial-scale=1")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  let tela;
  try { tela = HtmlService.createTemplateFromFile('Index'); }
  catch (err) { tela = HtmlService.createTemplateFromFile('Index.html'); }
  tela.urlAno = url + "?pag=ano";
  return tela
      .evaluate()
      .setTitle('🚀 SLA Regional')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
```

## 3. Botão na dashboard (`Index.html`)
Ache esta linha (perto do topo, depois de `<div class="topbar">`):
```html
    <div class="status-chip" id="statusCache">—</div>
```
e troque por:
```html
    <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap">
      <a class="btn" href="<?= urlAno ?>" target="_top">📅 Evolução do Ano</a>
      <div class="status-chip" id="statusCache">—</div>
    </div>
```

## 4. Publicar
Salve tudo → **Implantar → Gerenciar implantações → ✏️ → Versão: Nova versão → Implantar**
(sem isso o link continua com a versão antiga). O botão **📅 Evolução do Ano** aparece no topo da dashboard.

O que tem na página: filtros de estado, base e embarcador; cartões (SLA do ano, mês atual com variação,
melhor mês, chegou vencido); gráficos de SLA e de volume mês a mês; tabela Estados / Bases / Embarcadores
× meses (SLA Anjun, SLA Base, pacotes ou chegou vencido), com semáforo da meta 98%. Clique numa linha para filtrar.
