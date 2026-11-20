# -*- coding: utf-8 -*-
"""
vigia_srm.py - roda todo dia às 21h (workflow vigia.yml). Avisa ANTES de o robô das 04h cair:
  - a sessão salva já não funciona no SRM (caiu / foi derrubada), ou
  - a validade do token vence nas próximas HORAS_AVISO horas (o token do SRM vale 5 dias).
Só manda e-mail se houver problema. Não mexe em planilha nenhuma.

Também usado pelo run_cloud.py (validade_horas) para avisar no meio do dia.
"""
import base64
import datetime as dt
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from API.srm_api import SRM, SessaoExpirada, ErroSRM, ler_token   # noqa: E402

HORAS_AVISO = 48
COMO_RENOVAR = ("Como renovar (2 minutos): no notebook, dois cliques em\n"
                "C:\\GISELE\\CODIGOS\\NUVEM\\github\\atualizar_sessao.bat\n"
                "Entre no SRM NA JANELA QUE ABRIR, resolva o reCAPTCHA, espere a tela inicial do SRM\n"
                "e só então aperte ENTER na janela preta.")


def validade(session_file=None):
    """Data/hora (Brasília) em que o token salvo vence, ou None se não der para ler."""
    try:
        tok = ler_token(session_file) if session_file else ler_token()
        corpo = tok.split(".")[1]
        exp = json.loads(base64.urlsafe_b64decode(corpo + "=" * (-len(corpo) % 4))).get("exp")
        return dt.datetime.fromtimestamp(exp) if exp else None   # TZ=America/Sao_Paulo no workflow
    except Exception:
        return None


def validade_horas(session_file=None):
    v = validade(session_file)
    return None if v is None else (v - dt.datetime.now()).total_seconds() / 3600


def main():
    from run_cloud import alerta, log   # mesmo e-mail de alerta do robô
    v = validade()
    try:
        ok = SRM(log=log).sessao_ok()
    except SessaoExpirada:
        ok = False
    except ErroSRM as e:
        log(f"SRM não respondeu agora ({e}); o vigia tenta de novo amanhã.")
        return 0
    if not ok:
        log("VIGIA: a sessão do SRM JÁ CAIU")
        alerta("⚠️ SRM: a sessão JÁ CAIU - renove hoje, antes do robô das 04h",
               f"{dt.datetime.now():%d/%m %H:%M} - o vigia testou a sessão salva e o SRM recusou.\n"
               "Se não renovar, o robô das 04h não roda e as mensagens do WhatsApp das 09h não saem.\n\n" + COMO_RENOVAR)
        return 1
    if v is None:
        log("VIGIA: sessão ok (validade não informada no token)")
        return 0
    horas = (v - dt.datetime.now()).total_seconds() / 3600
    log(f"VIGIA: sessão ok · vence em {v:%d/%m %H:%M} ({horas:.0f}h)")
    if horas <= HORAS_AVISO:
        alerta(f"⏰ SRM: a sessão vence {v:%d/%m às %H:%M} - renove antes",
               f"A sessão do SRM vence em {v:%d/%m/%Y às %H:%M} (faltam {horas:.0f} horas).\n"
               "Depois disso o robô para e as mensagens do WhatsApp não saem.\n\n" + COMO_RENOVAR)
    return 0


if __name__ == "__main__":
    sys.exit(main())
