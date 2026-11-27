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
