# -*- coding: utf-8 -*-
"""
express_api.py - fala direto com a API interna do Express Anjun (sem abrir navegador), usando a
mesma sessao salva pelo LOGIN_MANAGE.py (CONTA/MANAGE.json, a mesma que o painel de HUB usa): o
token fica em localStorage "vue_admin_template_token-management" e vai no cabecalho "token".

Por que o Express e melhor que o SRM so pra telefone: a tela "Consulta de pedidos" ja traz o
campo "receiveMobile" (cifrado) de VARIOS pedidos numa unica consulta - nao precisa de 1 chamada
por waybill como o SRM precisa (packageInfoLimit). So depois e que decifra tudo junto, em lotes de
200, igual o SRM ja fazia (/user/sensitive/viewPlaintext - tem limite de poucas chamadas por hora,
mas conta por CHAMADA, nao por telefone dentro dela).
"""
import datetime as dt
import json
import os
from pathlib import Path

import requests

BASE_URL = "https://newmanage.anjunexpress.com"
SESSION_FILE = Path(os.environ.get("MANAGE_SESSAO") or Path(__file__).resolve().parent.parent / "CONTA" / "MANAGE.json")
CHAVE_TOKEN = "vue_admin_template_token-management"


class SessaoExpirada(Exception):
    """O token do MANAGE.json nao vale mais: rode OUTROS/LOGIN_MANAGE.py de novo."""


class ErroExpress(Exception):
    pass


def ler_token(session_file=SESSION_FILE):
    bruto = Path(session_file).read_text(encoding="utf-8") if Path(session_file).exists() else ""
    if not bruto.strip():
        raise SessaoExpirada(f"sessao nao encontrada ou vazia em {session_file}")
    estado = json.loads(bruto)
    for origem in estado.get("origins", []):
        for item in origem.get("localStorage", []):
            if item.get("name") == CHAVE_TOKEN and item.get("value"):
                return item["value"]
    raise SessaoExpirada("token nao encontrado no MANAGE.json (rode LOGIN_MANAGE.py de novo)")


class Express:
    def __init__(self, session_file=SESSION_FILE, log=print):
        self.log = log
        self.http = requests.Session()
        self.http.headers.update({
            "token": ler_token(session_file),
            "accept": "application/json, text/plain, */*",
            "accept-language": "pu",
            "content-type": "application/json",
            "origin": "https://manage.anjunexpress.com",
            "referer": "https://manage.anjunexpress.com/",
        })

    def _post(self, caminho, corpo, timeout=120):
        r = self.http.post(BASE_URL + caminho, json=corpo, timeout=timeout)
        if r.status_code in (401, 403):
            raise SessaoExpirada(f"HTTP {r.status_code} em {caminho}")
        if r.status_code >= 500:
            raise ErroExpress(f"HTTP {r.status_code} em {caminho}")
        dados = r.json()
        code = dados.get("code")
        if code in (401, 403) or ("token" in str(dados.get("msg", "")).lower() and code != 200):
            raise SessaoExpirada(f"{caminho}: {dados.get('msg')}")
        if code != 200:
            raise ErroExpress(f"{caminho}: code={code} msg={dados.get('msg')}")
        return dados.get("data")

    def _tarefas(self):
        dados = self._post("/admin/excelTask/page", {"pageNumber": 1, "pageSize": 50, "params": {}}, timeout=60) or {}
        return dados.get("records") or []

    def link_tarefa(self, tarefa):
        """Link do arquivo de uma tarefa da Lista de tarefas. Desde 17/12 o Express não manda mais o fileUrl
        na lista: o site pede GET /admin/excelTask/download?id= (devolve o link assinado do COS)."""
        url = tarefa.get("fileUrl") or tarefa.get("url") or tarefa.get("downloadUrl")
        if url or tarefa.get("status") != 2 or tarefa.get("isFailed"):
            return url
        r = self.http.get(BASE_URL + "/admin/excelTask/download", params={"id": tarefa["id"]}, timeout=60)
        d = (r.json() or {}).get("data")
        url = d if isinstance(d, str) else (d or {}).get("url")
        return url if url and url != "ok" else None

    def exportar_produtos(self, waybills, destino, timeout_min=20):
        """Consulta de pedidos > Exportar > Exportação em lote > "Informações dos Produtos" (02/12, caminho
        que a Gisele mostrou): uma exportação com até 100 mil AJs. Vai para a Lista de tarefas (/admin/excelTask/page).
        Retorna True (baixou) ou "SEM_DADOS"."""
        import time
        lista = [w for w in dict.fromkeys(waybills) if w][:100000]
        if not lista:
            return "SEM_DADOS"
        antes = {t.get("id") for t in self._tarefas()}
        self._post("/admin/batchNumberExport/orderItemInfo", {"numberType": 1, "numberList": lista})
        limite = time.time() + timeout_min * 60
        espera = 3
        while time.time() < limite:
            time.sleep(espera)
            espera = min(espera + 2, 15)
            novas = [t for t in self._tarefas() if t.get("id") not in antes]
            if not novas:
                continue
            tarefa = max(novas, key=lambda t: t.get("id") or 0)
            if tarefa.get("isFailed"):
                msg = tarefa.get("failedMessage") or ""
                if "Não há dados" in msg or "nao ha dados" in msg.lower():
                    return "SEM_DADOS"
                raise ErroExpress(f"exportacao de produtos falhou: {msg}")
            url = self.link_tarefa(tarefa)
            if url:
                destino = Path(destino)
                destino.parent.mkdir(parents=True, exist_ok=True)
                r = requests.get(url, timeout=600)
                r.raise_for_status()
                destino.write_bytes(r.content)
                self.log(f"   [EXPRESS] produtos: {tarefa.get('successCount')} linhas -> {destino.name}")
                return True
        raise ErroExpress(f"tempo limite de {timeout_min} min esperando a exportacao de produtos")

    def produtos(self, waybills, pasta):
        """{waybill: "produto 1; produto 2"} pela exportação "Informações dos Produtos"."""
        import pandas as pd
        destino = Path(pasta) / "PRODUTOS.xlsx"
        try:
            if self.exportar_produtos(waybills, destino) is not True:
                return {}
            df = pd.read_excel(destino, dtype=str)
        finally:
            destino.unlink(missing_ok=True)
        norm = {c: "".join(ch for ch in str(c).lower() if ch.isalnum()) for c in df.columns}
        c_wb = next((c for c in df.columns if df[c].astype(str).str.match(r"^AJ\d{6,}").mean() > .8), None)
        c_pr = next((c for c, n in norm.items() if any(k in n for k in ("nomedoproduto", "nomedoitem", "produto", "descricao", "itemname", "goodsname", "productname"))), None)
        if c_wb is None or c_pr is None:
            raise ErroExpress(f"exportacao de produtos: colunas nao reconhecidas ({list(df.columns)[:20]})")
        out = {}
        for wb, pr in zip(df[c_wb].astype(str).str.strip(), df[c_pr].fillna("").astype(str).str.strip()):
            if wb and pr and pr.lower() not in ("nan", "--", "-"):
                atual = out.get(wb, [])
                if pr not in atual:
                    out[wb] = atual + [pr]
        return {wb: "; ".join(v)[:200] for wb, v in out.items()}

    def telefones(self, waybills, dias_criacao=20, tam_pagina=1000, max_paginas=30):
        """Telefone do destinatario de uma lista de waybills, direto do Express:
        1) /admin/orderWaybill/page ja traz 'receiveMobile' (cifrado) de varios pedidos numa unica
           consulta - filtra por waybillNumberList (se o backend ignorar o filtro, o periodo de
           criacao abaixo limita o tanto de pagina que precisa varrer, e o pareamento e sempre pelo
           waybillNumber de cada registro, nunca pela posicao).
        2) /user/sensitive/viewPlaintext decifra todos de uma vez (lotes de 200).
        Devolve {waybill: telefone (so digitos)}. Waybill sem telefone/erro isolado e so ignorado."""
        alvo = set(w for w in waybills if w)
        if not alvo:
            return {}
        fim = dt.date.today() + dt.timedelta(days=1)
        ini = fim - dt.timedelta(days=dias_criacao)
        cifrados = {}
        pag = 1
        while pag <= max_paginas and len(cifrados) < len(alvo):
            dados = self._post("/admin/orderWaybill/page", {
                "pageSize": tam_pagina, "pageNumber": pag,
                "params": {"waybillNumberList": list(alvo),
                           "createTimeStart": f"{ini} 00:00:00", "createTimeEnd": f"{fim} 23:59:59"},
            }) or {}
            recs = dados.get("records") or []
            for r in recs:
                wb, cif = r.get("waybillNumber"), r.get("receiveMobile")
                if wb in alvo and cif:
                    cifrados[wb] = cif
            total = dados.get("total") or 0
            if len(recs) < tam_pagina or pag * tam_pagina >= total:
                break
            pag += 1

        out = {}
        itens = list(cifrados.items())
        for i in range(0, len(itens), 200):
            lote = itens[i:i + 200]
            campos = {f"f{j}": cif for j, (_, cif) in enumerate(lote)}
            try:
                decif = self._post("/user/sensitive/viewPlaintext", {"data": campos}, timeout=60) or {}
            except ErroExpress:
                continue
            for j, (wb, _) in enumerate(lote):
                tel = decif.get(f"f{j}")
                if tel:
                    digitos = "".join(ch for ch in tel if ch.isdigit())
                    if digitos:
                        out[wb] = digitos
        return out
