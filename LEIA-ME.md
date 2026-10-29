# Robô Anjun SRM na nuvem: GitHub Actions (grátis)

O GitHub liga um computador na nuvem nos horários agendados, busca SLA e BACKLOG de todos os estados **direto pela API do SRM** (sem navegador) e grava **direto nas Planilhas Google `BD_*`** das pastas "Bases Consolidadas" (mesmo arquivo, mesmo ID: Apps Script e dashboards continuam iguais; não precisa mais do Conversor). Depois ele desliga sozinho.
**O notebook pode ficar desligado. Não tem custo e não pede cartão.**

- Horários padrão: **04h** (SLA + Backlog, ~45 min) , **15h** todo dia e **19h** de segunda a sexta (só Backlog, ~9 min), horário de Brasília. Assim cabe nos 2.000 minutos grátis do mês.
- Plano grátis (repositório privado): **2.000 minutos por mês**. Depois do primeiro teste, veja quanto tempo leva uma rodada e ajuste os horários, se precisar.
- O teste no Colab (23/09/2026) confirmou que o portal aceita a sua sessão fora do notebook.

> A pasta `NUVEM\cloudrun` era da opção paga (Google Cloud Run) e **não é usada** aqui. Pode ignorar ou apagar.

---

## Passo 1: autorizar o robô a gravar no seu Drive (uma vez, ~10 min, grátis)

Em https://console.cloud.google.com (logada na conta dona do Drive). **Não precisa ativar faturamento.**

1. No topo, clique no **seletor de projeto > Novo projeto**. Nome: `robo-anjun`. Clique em **Criar** e depois selecione o projeto.
2. Menu **APIs e serviços > Biblioteca**: procure **Google Drive API** e clique em **Ativar**.
3. Menu **APIs e serviços > Tela de permissão OAuth** (ou "Google Auth Platform"), depois **Começar**:
   - Nome do app: `Robo Anjun`. E-mail de suporte: o seu.
   - Público: **Externo** (conta @gmail) ou **Interno** (conta da empresa).
   - Contato: o seu e-mail. Aceite e clique em **Criar**.
   - Se escolheu **Externo**: vá em **Público** e clique em **Publicar app** para ficar "Em produção". **Importante:** no modo "Teste", a autorização expira a cada 7 dias.
4. **Clientes** (ou **Credenciais**) **> Criar cliente**. Tipo: **App para computador**. Nome: `robo`. Clique em **Criar** e depois em **Baixar JSON**.
5. Salve o arquivo baixado **nesta pasta** (`C:\GISELE\CODIGOS\NUVEM\github\`) com o nome **`client_secret.json`**.
6. Dê dois cliques em **`1_autorizar_drive.bat`**. O navegador abre. Entre na conta do Drive e clique em **Permitir**.
   Se aparecer *"O Google não verificou este app"*, clique em **Avançado > Acessar Robo Anjun**. O app é seu.
   No fim, deve aparecer `[OK]` para as duas pastas.

## Passo 2: instalar o Git e o GitHub CLI (uma vez, grátis)

Abra o **Prompt de Comando** e rode as duas linhas:
```
winget install --id Git.Git -e
winget install --id GitHub.cli -e
```
Depois, **feche o Prompt de Comando**.

## Passo 3: mandar o robô para o GitHub

1. Rode `C:\GISELE\CODIGOS\OUTROS\LOGIN.py` para ter uma sessão fresca.
2. Dê dois cliques em **`2_configurar_github.bat`**:
   - Ele mostra um código e abre o navegador. Cole o código no GitHub e autorize.
   - Ele cria o repositório **privado** `robo-anjun`, envia o robô e guarda os segredos (sessão do SRM e autorização do Drive). Os segredos ficam criptografados e **não aparecem** no código.
   - Pergunta se você quer alerta por e-mail. É recomendado, mas precisa de uma senha de app do Gmail (veja `NUVEM\README_SETUP.md`, passo 2).

## Passo 4: testar

```
rodar_agora.bat GO
```
Acompanhe em **github.com > robo-anjun > aba Actions**. Clique na rodada para ver o passo a passo.
Ao terminar, confira no Drive se `BD_GO.xlsx` foi atualizado nas pastas de SLA e BACKLOG. Anote **quanto tempo levou**.

## Passo 5: desligar o robô do notebook

Abra o **Agendador de Tarefas do Windows** e **desative** a tarefa `Robo Anjun SRM`. Se ficar ativa, as duas versões gravam os mesmos arquivos.

---

## No dia a dia

| Situação | O que fazer |
|---|---|
| Chegou o e-mail "a sessão caiu" (ou a rodada falhou) | Dois cliques em `atualizar_sessao.bat`, resolva o reCAPTCHA e aperte ENTER |
| Quer rodar fora de hora | `rodar_agora.bat` (todos) ou `rodar_agora.bat GO DF` |
| Mudar os horários | No GitHub, edite `.github/workflows/robo-anjun.yml`, linha `cron`. As horas ficam em UTC, que é Brasília **+3**. Ex.: 07h e 13h é `"0 10,16 * * *"` |
| Ver quantos minutos já usou | github.com > sua foto > **Settings > Billing and plans** |
| Alterou o robô (`SLA.py` / `BACKLOG.py`) | Aplique a mudança também em `robo\START\` (ou peça ao Claude) e rode `2_configurar_github.bat` de novo |

**Segredos:** `client_secret.json`, `token_drive.json` e `SRM.json` dão acesso às suas contas. Não compartilhe esses arquivos. O `.gitignore` impede que eles subam para o GitHub.

## Como funciona a versão nuvem (em `robo\`) — desde 28/10/2026

- `run_cloud.py`: confere a sessão pela API; se caiu, avisa (e-mail do GitHub "Run failed" + alerta opcional) e para.
- `API\srm_api.py`: mesma API do notebook (`CODIGOS\API`): pageQuery → exportAll → fila → download do Excel temporário.
- SLA: mês atual, enxuto (`FUNCTIONS\enxugar.py`) → planilha `BD_<UF>` da pasta de SLA (`PASTA_SLA`).
- BACKLOG: mês passado + mês atual até ontem → planilha `BD_<UF>` da pasta de Backlog (`PASTA_BACKLOG`); rodada completa refaz o `BD_GERAL`.
- `drive_api.atualizar_planilha`: envia o Excel convertendo para Planilha Google; se ela já existe, troca o conteúdo mantendo o ID. Nenhum `.xlsx` fica no Drive.
- `START\` e `FUNCTIONS\download.py` (versão com navegador) não são mais usados.
