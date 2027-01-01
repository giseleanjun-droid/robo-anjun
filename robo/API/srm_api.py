# -*- coding: utf-8 -*-
"""
srm_api.py - fala direto com a API interna do SRM Anjun (sem abrir navegador).

Usa o mesmo login salvo pelo LOGIN.py (CONTA/SRM.json): o token fica em
localStorage "anjun-user" -> "token" e vai no cabeçalho "token" de cada chamada.

Fluxo da exportação (o mesmo que a tela faz):
  1. /admin/package/pageQuery   -> conta quantos pacotes o filtro traz
  2. /admin/package/exportAll   -> pede o Excel (fica na fila de exportação)
  3. /admin/excelTask/page      -> acompanha a fila até aparecer o link do arquivo
  4. GET fileUrl                -> baixa o .xlsx
"""
import json
import os
import time
import datetime as dt
from pathlib import Path

import requests

BASE_URL = "https://newsupplier.anjunexpress.com"
SESSION_FILE = Path(os.environ.get("SRM_SESSAO") or Path(__file__).resolve().parent.parent / "CONTA" / "SRM.json")
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36")

# searchTimeType: qual data o filtro usa (menu "Tempo de Criação" da tela)
TEMPO_ENTRADA_PONTO = 1          # "Tempo de entrada no ponto"   -> storageStartTime/EndTime
TEMPO_ESTIMADO_ENTREGA = 5       # "Tempo Estimado de Entrega"   -> expectedDeliveredStartTime/EndTime
CAMPOS_DATA = {
    TEMPO_ENTRADA_PONTO: ("storageStartTime", "storageEndTime"),
    TEMPO_ESTIMADO_ENTREGA: ("expectedDeliveredStartTime", "expectedDeliveredEndTime"),
}

# packageStatus: códigos da combobox "Status do Pacote"
# Aguardando entrada=0, Aguardando entrega=2, Em rota=3, Anormal=9, Pocote armazenado=29
STATUS_BACKLOG = [2, 3, 9, 29, 0]


class SessaoExpirada(Exception):
    """O token do SRM.json não vale mais: rode OUTROS/LOGIN.py de novo."""


class ErroSRM(Exception):
    pass


def ler_token(session_file=SESSION_FILE):
    if not Path(session_file).exists():
        raise SessaoExpirada(f"sessao nao encontrada em {session_file}")
    estado = json.loads(Path(session_file).read_text(encoding="utf-8"))
    for origem in estado.get("origins", []):
        if "anjunexpress.com" not in origem.get("origin", ""):
            continue
        for item in origem.get("localStorage", []):
            if item["name"] == "anjun-user":
                token = json.loads(item["value"]).get("token")
                if token:
                    return token
    raise SessaoExpirada("token nao encontrado no SRM.json (faça o login de novo)")


def filtro_pacotes(estado, inicio, fim, tipo_tempo, status=None):
    """Monta o 'params' igual ao que a tela 'Consulta de pacotes' envia."""
    campo_ini, campo_fim = CAMPOS_DATA[tipo_tempo]
    return {
        "type": 0, "searchTimeType": tipo_tempo, "number": "",
        "packageStatus": status, "consigneeId": None, "delivererId": None,
        "siteIdList": [], "receiveStateList": [estado] if isinstance(estado, str) else list(estado),
        "reason": "", "problemType": "", "problemTypeSub": "", "claimsState": "",
        "processingResult": "", "businessModel": "", "customerIds": None, "merchantIds": None,
        "receiveName": "", "receiveZipcode": "", "invoiceAccessKey": "", "orderType": 0,
        "waybillNumberList": [],
        campo_ini: f"{inicio} 00:00:00",
        campo_fim: f"{fim} 23:59:59",
    }


class SRM:
    def __init__(self, session_file=SESSION_FILE, log=print):
        self.log = log
        self.http = requests.Session()
        self.http.headers.update({
            "token": ler_token(session_file),
            "accept": "application/json, text/plain, */*",
            # sem "pu" (português) o exportAll responde 500
            "accept-language": "pu",
            "content-type": "application/json",
            "origin": BASE_URL,
            "referer": BASE_URL + "/",
            "user-agent": UA,
        })

    def _post(self, caminho, corpo, timeout=180):
        try:
            r = self.http.post(BASE_URL + caminho, json=corpo, timeout=timeout)
        except requests.exceptions.ConnectionError as e:
            # 01/01: depois de uma espera longa o SRM fecha as conexoes guardadas e o pedido nem sai (Broken pipe).
            # So nesse caso abre conexao nova e repete; tempo esgotado nao repete (o pedido pode ter chegado).
            if not any(x in str(e) for x in ("Broken pipe", "RemoteDisconnected", "Connection reset")):
                raise
            self.http.close()
            r = self.http.post(BASE_URL + caminho, json=corpo, timeout=timeout)
        if r.status_code in (401, 403):
            raise SessaoExpirada(f"HTTP {r.status_code} em {caminho}")
        if r.status_code >= 500 or r.status_code == 504:
            raise ErroSRM(f"HTTP {r.status_code} em {caminho}")
        dados = r.json()
        code = dados.get("code")
        # 24/12: o SRM passou telas de /admin para /supplier ("Resource not found" = nada foi executado): tenta o novo
        if code != 200 and caminho.startswith("/admin/") and "resource not found" in str(dados.get("msg", "")).lower():
            return self._post("/supplier/" + caminho[len("/admin/"):], corpo, timeout)
        if code in (401, 403) or "login" in str(dados.get("msg", "")).lower():
            raise SessaoExpirada(f"{caminho}: {dados.get('msg')}")
        if code != 200:
            raise ErroSRM(f"{caminho}: code={code} msg={dados.get('msg')}")
        return dados.get("data")

    def sessao_ok(self):
        """True/False = o SRM respondeu (sessão vale ou não). Sem resposta: ErroSRM (site fora do ar)."""
        ultimo = None
        for tentativa in range(3):
            try:
                r = self.http.get(BASE_URL + "/user/pm/account/getUserInfo", timeout=60)
                break
            except requests.RequestException as e:
                ultimo = e
                time.sleep(30 * (tentativa + 1))
        else:
            raise ErroSRM(f"SRM fora do ar / sem resposta: {ultimo}")
        if r.status_code >= 500:
            raise ErroSRM(f"SRM com erro HTTP {r.status_code}")
        try:
            return r.status_code == 200 and r.json().get("code") == 200
        except ValueError:
            return False

    def contar(self, params):
        dados = self._post("/admin/package/pageQuery",
                           {"pageNumber": 1, "pageSize": 1, "params": params})
        return int(dados.get("total") or 0)

    def link_tarefa(self, tarefa):
        """Link do arquivo de uma tarefa. Desde 17/12 a lista não manda mais o fileUrl: o site pede
        GET /admin/excelTask/download?id= (devolve o link assinado do COS)."""
        url = tarefa.get("fileUrl")
        if url or tarefa.get("status") != 2 or tarefa.get("isFailed"):
            return url
        try:
            r = self.http.get(BASE_URL + "/admin/excelTask/download", params={"id": tarefa["id"]}, timeout=60)
            d = (r.json() or {}).get("data")
        except Exception:
            return None
        url = d if isinstance(d, str) else (d or {}).get("url")
        return url if url and url != "ok" else None

    def _tarefas(self):
        dados = self._post("/admin/excelTask/page", {
            "pageNumber": 1, "pageSize": 50,
            "params": {"startTimeBegin": "", "startTimeEnd": "", "taskTab": "today"},
        }, timeout=60)
        return dados.get("records") or []

    def exportar(self, params, destino, timeout_min=20, esperado=None):
        """
        Pede a exportação e baixa o .xlsx em 'destino'.
        'esperado' = quantos pacotes o pageQuery contou: a tarefa certa na fila é a que tem esse
        tamanho (outras exportações ao mesmo tempo - outro job, a tela do SRM - nao se misturam).
        Retorna True (baixou) ou "SEM_DADOS". Levanta ErroSRM se a tarefa falhar.
        """
        antes = {t["id"] for t in self._tarefas()}
        self._post("/admin/package/exportAll", {"params": params})
        folga = max(20, int((esperado or 0) * 0.002))   # dados mudam um pouco entre a contagem e o export

        def tamanho(t):
            return t.get("estimateCount") or t.get("totalCount") or 0

        limite = time.time() + timeout_min * 60
        espera = 2
        while time.time() < limite:
            time.sleep(espera)
            espera = min(espera + 1, 10)
            novas = [t for t in self._tarefas() if t["id"] not in antes]
            if esperado is not None:
                novas = [t for t in novas if abs(tamanho(t) - esperado) <= folga]
            if not novas:
                continue
            tarefa = (min(novas, key=lambda t: (abs(tamanho(t) - esperado), -t["id"])) if esperado is not None
                      else max(novas, key=lambda t: t["id"]))
            if tarefa.get("isFailed"):
                msg = tarefa.get("failedMessage") or ""
                if "Não há dados" in msg or "nao ha dados" in msg.lower():
                    return "SEM_DADOS"
                raise ErroSRM(f"exportacao falhou: {msg}")
            url = self.link_tarefa(tarefa)
            if url:
                self._baixar(url, destino)
                self.log(f"   [API] {tarefa.get('successCount')} linhas -> {Path(destino).name}")
                return True
        raise ErroSRM(f"tempo limite de {timeout_min} min esperando a exportacao")

    def perdas(self, inicio, fim):
        """Controle de Perdas de VERDADE (não inferido do export): /admin/lmLossResponsibility/pm/page.
        'inicio'/'fim' em "YYYY-MM-DD". Devolve a lista de registros (cada um com waybillNumber,
        preFineAmount, responsibilityTime, responsibilityTypeName, siteName...)."""
        params = {"waybillNumberList": [], "scanOrderNumberList": [], "responsibilityTypeList": [],
                  "responsibilityStartTime": f"{inicio} 00:00:00", "responsibilityEndTime": f"{fim} 23:59:59",
                  "delivererId": None, "isTest": 1}
        out, pag = [], 1
        while True:
            dados = self._post("/admin/lmLossResponsibility/pm/page", {"pageNumber": pag, "pageSize": 1000, "params": params}) or {}
            recs = dados.get("records") or []
            out += recs
            if len(recs) < 1000:
                return out
            pag += 1

    def acareacoes(self, inicio, fim, todas=False):
        """Tratamento de Acareação (Fake delivery / Reclamação Comercial / Reclame Aqui), filtrado pela data
        de vencimento (abortTime) - /admin/complaintWorkOrder/getPage. 'inicio'/'fim' em "YYYY-MM-DD".
        Só devolve os casos ainda ABERTOS (closedLoopTime vazio - a base ainda precisa validar);
        todas=True devolve também os finalizados (28/12, Dash Master: a mesma consulta, sem nada a mais no SRM)."""
        params = {"testData": 1, "registerTime": None, "registerTimeEnd": None, "newReplyTime": None, "newReplyTimeEnd": None,
                  "abortTime": f"{inicio} 00:00:00", "abortTimeEnd": f"{fim} 23:59:59",
                  "delivererReplyTimeStart": None, "delivererReplyTimeEnd": None, "waybillNumberList": [], "scanNumberList": []}
        out, pag = [], 1
        while True:
            dados = self._post("/admin/complaintWorkOrder/getPage", {"pageNumber": pag, "pageSize": 1000, "params": params}) or {}
            recs = dados.get("records") or []
            out += recs
            if len(recs) < 1000:
                break
            pag += 1
        return out if todas else [r for r in out if not r.get("closedLoopTime")]

    def exportar_perdas(self, inicio, fim, destino, is_test=1, timeout_min=10):
        """Centro de Gestão > Gestão da Qualidade > Controle de Perdas > "Exportar" (02/12): o mesmo arquivo que
        a Gisele baixava à mão para a pasta "3. Controle de Perdas" (N. Perdas_Mês). Filtro = Tempo de
        Determinação de Responsabilidade. Retorna True (baixou) ou "SEM_DADOS"."""
        corpo = {"waybillNumberList": [], "scanOrderNumberList": [], "responsibilityTypeList": [],
                 "responsibilityStartTime": f"{inicio} 00:00:00", "responsibilityEndTime": f"{fim} 23:59:59",
                 "delivererId": None, "isTest": is_test}
        antes = {t["id"] for t in self._tarefas()}
        self._post("/admin/lmLossResponsibility/pm/export", corpo)
        limite = time.time() + timeout_min * 60
        espera = 3
        while time.time() < limite:
            time.sleep(espera)
            espera = min(espera + 2, 15)
            novas = [t for t in self._tarefas() if t["id"] not in antes]
            if not novas:
                continue
            tarefa = max(novas, key=lambda t: t["id"])
            if tarefa.get("isFailed"):
                msg = tarefa.get("failedMessage") or ""
                if "Não há dados" in msg or "nao ha dados" in msg.lower():
                    return "SEM_DADOS"
                raise ErroSRM(f"exportacao de perdas falhou: {msg}")
            url = self.link_tarefa(tarefa)
            if url:
                self._baixar(url, destino)
                self.log(f"   [API] perdas {inicio} a {fim}: {tarefa.get('successCount')} linhas -> {Path(destino).name}")
                return True
        raise ErroSRM(f"tempo limite de {timeout_min} min esperando a exportacao de perdas")

    def exportar_destinatarios(self, waybills, destino, timeout_min=20):
        """Consulta de pacotes > Exportar em lote > "Exportar dados dos destinatários" (02/12, caminho que a
        Gisele mostrou): UMA exportação com até 100 mil AJs traz os dados do destinatário (telefone incluso),
        em vez de 1 chamada por AJ. Vai para a mesma fila (/admin/excelTask/page). Retorna True ou "SEM_DADOS"."""
        lista = [w for w in dict.fromkeys(waybills) if w][:100000]
        if not lista:
            return "SEM_DADOS"
        antes = {t["id"] for t in self._tarefas()}
        self._post("/admin/package/batchRecipientInfoExport", {"packageType": 1, "numberLists": lista})
        limite = time.time() + timeout_min * 60
        espera = 3
        while time.time() < limite:
            time.sleep(espera)
            espera = min(espera + 2, 15)
            novas = [t for t in self._tarefas() if t["id"] not in antes]
            if not novas:
                continue
            tarefa = max(novas, key=lambda t: t["id"])
            if tarefa.get("isFailed"):
                msg = tarefa.get("failedMessage") or ""
                if "Não há dados" in msg or "nao ha dados" in msg.lower():
                    return "SEM_DADOS"
                raise ErroSRM(f"exportacao de destinatarios falhou: {msg}")
            url = self.link_tarefa(tarefa)
            if url:
                self._baixar(url, destino)
                self.log(f"   [API] destinatarios: {tarefa.get('successCount')} linhas -> {Path(destino).name}")
                return True
        raise ErroSRM(f"tempo limite de {timeout_min} min esperando a exportacao de destinatarios")

    def telefones_lote(self, waybills, pasta):
        """{waybill: telefone (só dígitos)} pela exportação de destinatários (ver exportar_destinatarios)."""
        import pandas as pd
        destino = Path(pasta) / "DESTINATARIOS.xlsx"
        try:
            if self.exportar_destinatarios(waybills, destino) is not True:
                return {}
            df = pd.read_excel(destino, dtype=str)
        finally:
            destino.unlink(missing_ok=True)   # dado pessoal: o arquivo não fica guardado
        norm = {c: "".join(ch for ch in str(c).lower() if ch.isalnum()) for c in df.columns}
        c_wb = next((c for c, n in norm.items() if "waybill" in n), None)
        if c_wb is None:   # sem cabeçalho conhecido: a coluna em que os valores começam com AJ
            c_wb = next((c for c in df.columns if df[c].astype(str).str.match(r"^AJ\d{6,}").mean() > .8), None)
        c_tel = next((c for c, n in norm.items() if any(k in n for k in ("celular", "telefone", "mobile", "phone", "contato"))), None)
        if c_wb is None or c_tel is None:
            raise ErroSRM(f"exportacao de destinatarios: colunas nao reconhecidas ({list(df.columns)[:15]})")
        out = {}
        for wb, tel in zip(df[c_wb].astype(str).str.strip(), df[c_tel].fillna("").astype(str)):
            dig = "".join(ch for ch in tel if ch.isdigit())
            if wb and len(dig) >= 10 and "*" not in tel:
                out[wb] = dig
        return out

    def telefones(self, waybills, workers=10):
        """Telefone do destinatário de uma lista de waybills, direto da API (sem clicar na tela):
        1) /admin/package/packageInfoLimit por waybill -> campo 'receiveMobile' vem cifrado
        2) /user/sensitive/viewPlaintext decifra todos de uma vez (lotes de 200)
        Devolve {waybill: telefone (só dígitos)}. Waybill sem telefone/erro isolado é só ignorado."""
        import concurrent.futures

        def um(wb):
            try:
                info = self._post("/admin/package/packageInfoLimit", {"waybillNumber": wb}, timeout=30)
                return wb, (info or {}).get("receiveMobile")
            except SessaoExpirada:
                raise
            except (ErroSRM, requests.RequestException):
                return wb, None

        cifrados = {}
        with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as ex:
            for wb, cif in ex.map(um, waybills):
                if cif:
                    cifrados[wb] = cif

        out = {}
        itens = list(cifrados.items())
        for i in range(0, len(itens), 200):
            lote = itens[i:i + 200]
            campos = {f"f{j}": cif for j, (_, cif) in enumerate(lote)}
            try:
                dados = self._post("/user/sensitive/viewPlaintext", {"data": campos}, timeout=60) or {}
            except (ErroSRM, requests.RequestException):
                continue
            for j, (wb, _) in enumerate(lote):
                tel = dados.get(f"f{j}")
                if tel:
                    digitos = "".join(ch for ch in tel if ch.isdigit())
                    if digitos:
                        out[wb] = digitos
        return out

    def _baixar(self, url, destino):
        destino = Path(destino)
        destino.parent.mkdir(parents=True, exist_ok=True)
        tmp = destino.with_suffix(".part")
        with requests.get(url, stream=True, timeout=600) as r:
            r.raise_for_status()
            with open(tmp, "wb") as f:
                for bloco in r.iter_content(1 << 20):
                    f.write(bloco)
        tmp.replace(destino)


def dividir_periodo(inicio, fim, partes):
    """Divide [inicio, fim] (YYYY-MM-DD) em N pedaços sem sobreposição."""
    ini, fim_d = dt.date.fromisoformat(inicio), dt.date.fromisoformat(fim)
    dias = (fim_d - ini).days + 1
    partes = max(1, min(partes, dias))
    tam = dias // partes
    saida = []
    for i in range(partes):
        a = ini + dt.timedelta(days=i * tam)
        b = fim_d if i == partes - 1 else ini + dt.timedelta(days=(i + 1) * tam - 1)
        saida.append((a.isoformat(), b.isoformat()))
    return saida


def exportar_periodo(srm, estado, inicio, fim, tipo_tempo, pasta_temp, prefixo, status=None):
    """
    Exporta um período; se o SRM der timeout/erro, divide ao meio e tenta de novo
    (mesma ideia do backfill do robô antigo). Devolve a lista de arquivos baixados.
    """
    """'estado' pode ser uma UF ("GO") ou uma lista (["AC", "MS"]): uma exportação só para todas."""
    params = filtro_pacotes(estado, inicio, fim, tipo_tempo, status)
    rotulo = estado if isinstance(estado, str) else "+".join(estado)
    srm.log(f"   [API] {rotulo} {inicio} a {fim}")
    try:
        total = srm.contar(params)
        if total == 0:
            srm.log("   [AVISO] SRM: nao ha dados neste periodo.")
            return []
        destino = Path(pasta_temp) / f"{prefixo}_{rotulo.replace('+', '-')}_{inicio}_{fim}.xlsx"
        res = srm.exportar(params, destino, esperado=total)
        return [] if res == "SEM_DADOS" else [destino]
    except SessaoExpirada:
        raise
    except (ErroSRM, requests.RequestException) as e:
        if inicio == fim:
            raise ErroSRM(f"{rotulo} {inicio}: {e}")
        srm.log(f"   [AVISO] {e} -> dividindo o periodo")
        arquivos = []
        for a, b in dividir_periodo(inicio, fim, 2):
            arquivos += exportar_periodo(srm, estado, a, b, tipo_tempo, pasta_temp, prefixo, status)
        return arquivos
