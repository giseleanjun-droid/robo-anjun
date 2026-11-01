# 📅 Evolução do Ano — como instalar (projeto do SLA GO, uns 5 minutos)

Página dentro da MESMA dashboard (mesmo link, mesmo "Somente eu"). Ela lê a planilha
`_EVOLUCAO_MENSAL_DADOS` que o robô atualiza todo dia às 04h (abas MENSAL, DIARIO, CIDADES,
OCORRENCIAS, DIARIO_EMB, MOTORISTAS e HUBS).

## 📋 Fechamento do Mês (página nova, por base)
1. Abra `EvolucaoAno.gs` → **Ctrl+A** → cole o conteúdo novo. Faça o mesmo com `Ano.html`.
2. **+ → HTML** com o nome `Fechamento` → cole o conteúdo de `Fechamento.html`.
3. No `Dashboard_Back.gs`, na função `doGet`, logo depois da linha `const url = ScriptApp.getService().getUrl();`, cole:
```javascript
  if (e && e.parameter && e.parameter.pag === "fechamento") {
    const t = HtmlService.createTemplateFromFile("Fechamento");
    t.urlBase = url;
    return t.evaluate().setTitle("📋 Fechamento do Mês")
      .addMetaTag("viewport", "width=device-width, initial-scale=1")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
```
4. Salve → **Implantar → Gerenciar implantações → ✏️ → Nova versão → Implantar**.
5. Abra pela **Evolução do Ano**, no botão **📋 Fechamento do Mês**. O botão **🖨️ Gerar PDF** salva a base escolhida (Salvar como PDF).

Cada mês: `python fechamento.py baixar AAAA-MM` e `python fechamento.py publicar AAAA-MM` (pasta `robo`).

## Já instalou a primeira versão? Só troque os 2 arquivos
1. No Apps Script do "1. Gestão SLA_GO", abra `EvolucaoAno.gs` → **Ctrl+A** → apague → cole o conteúdo novo de `EvolucaoAno.gs`.
2. Abra `Ano.html` → **Ctrl+A** → apague → cole o conteúdo novo de `Ano.html`.
3. Salve → **Implantar → Gerenciar implantações → ✏️ → Versão: Nova versão → Implantar**.

O `doGet` e o botão no `Index.html` continuam iguais (passos 2 e 3 abaixo, só para instalação do zero).

## Instalação do zero
### 1. Arquivos novos
1. **+ → Script** com o nome `EvolucaoAno` → cole o conteúdo de `EvolucaoAno.gs`.
2. **+ → HTML** com o nome `Ano` → cole o conteúdo de `Ano.html`.

### 2. Trocar a função `doGet` (no `Dashboard_Back.gs`)
Troque **o bloco inteiro** `function doGet() { ... }` por:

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

### 3. Botão na dashboard (`Index.html`)
Troque a linha `<div class="status-chip" id="statusCache">—</div>` por:
```html
    <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap">
      <a class="btn" href="<?= urlAno ?>" target="_top">📅 Evolução do Ano</a>
      <div class="status-chip" id="statusCache">—</div>
    </div>
```

### 4. Publicar
Salve tudo → **Implantar → Gerenciar implantações → ✏️ → Nova versão → Implantar**.

## O que tem na página
- **Filtros:** período (ano todo ou um mês), estado, base, cidade, embarcador.
- **Visão Geral:** cartões (SLA Anjun, SLA Base, quanto falta p/ 98%, inbound, entregues, não entregue,
  chegou vencido, melhor/pior mês, base mais crítica); evolução diária (semanal no ano todo); SLA e volume
  mês a mês por estado; ocorrências; rankings de bases e cidades; matriz × meses.
- **Desempenho Diário:** a malha (indicadores × dias/semanas/meses, com total) e bases × período.
- **Embarcadores:** SLA × SLA Base, pontos perdidos, ranking, destaques × geral por dia, mapa base × embarcador.
- **Ofensores:** bases, motoristas, cidades e HUBs.
O embarcador existe a partir de maio (os BDs de jan–abr não têm essa coluna).
