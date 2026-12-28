# -*- coding: utf-8 -*-
"""
drive_api.py - envia arquivos para o "Meu Drive" pela API do Google Drive.

Substitui o shutil.copy para G:\\Meu Drive\\... (que so existe no notebook).

- Autentica com o token da SUA conta Google (gerado uma vez por autorizar_drive.py).
- Anda pelas pastas pelo nome ("1. SLA_.../3. BD_GO/Bases Consolidadas"), criando se faltar.
- Se ja existir um arquivo com o mesmo nome na pasta, ATUALIZA o conteudo (mesmo ID,
  entao links, IMPORTRANGE e Apps Script que apontam para o arquivo continuam funcionando).

Variavel de ambiente:
  DRIVE_TOKEN = caminho do token_drive.json  (padrao: ./token_drive.json)
"""
import os
import time
from pathlib import Path

SCOPES = ["https://www.googleapis.com/auth/drive"]
PASTA_MIME = "application/vnd.google-apps.folder"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

_servico = None
_cache_pastas = {}


def _svc():
    global _servico
    if _servico is None:
        from google.oauth2.credentials import Credentials
        from google.auth.transport.requests import Request
        from googleapiclient.discovery import build

        token = Path(os.environ.get("DRIVE_TOKEN", Path(__file__).with_name("token_drive.json")))
        if not token.exists():
            raise FileNotFoundError(f"token do Drive nao encontrado: {token} (rode autorizar_drive.py)")
        import json
        if json.loads(token.read_text(encoding="utf-8")).get("type") == "service_account":
            # Conta de servico: nao vence. So enxerga as pastas compartilhadas com ela e so
            # ATUALIZA planilhas que ja existem (conta de servico nao tem espaco para criar arquivo).
            from google.oauth2 import service_account
            cred = service_account.Credentials.from_service_account_file(str(token), scopes=SCOPES)
        else:
            cred = Credentials.from_authorized_user_file(str(token), SCOPES)
            if not cred.valid:
                cred.refresh(Request())
        # o padrão da biblioteca espera só 60s; converter GO/DF (7-9 milhões de células) leva mais
        # (19/11: BD_GO falhou 4x com "The read operation timed out")
        # build_http() é a conexão padrão da biblioteca (trata o 308 do envio em partes); só troca a espera
        from google_auth_httplib2 import AuthorizedHttp
        from googleapiclient.http import build_http
        h = build_http()
        h.timeout = 600
        _servico = build("drive", "v3", http=AuthorizedHttp(cred, http=h), cache_discovery=False)
    return _servico


def _esc(nome: str) -> str:
    return nome.replace("\\", "\\\\").replace("'", "\\'")


ATALHO_MIME = "application/vnd.google-apps.shortcut"


def _filho(svc, pai_id: str, nome: str, pasta: bool):
    """id do item 'nome' dentro de pai_id. Para pastas, aceita tambem ATALHO para pasta
    (pastas compartilhadas com voce aparecem assim no Meu Drive)."""
    if pasta:
        tipo = f"(mimeType = '{PASTA_MIME}' or mimeType = '{ATALHO_MIME}')"
    else:
        tipo = f"mimeType != '{PASTA_MIME}' and mimeType != '{ATALHO_MIME}'"
    q = f"'{pai_id}' in parents and name = '{_esc(nome)}' and trashed = false and {tipo}"
    r = svc.files().list(q=q, fields="files(id,mimeType,shortcutDetails)",
                         orderBy="modifiedTime desc", pageSize=10, spaces="drive",
                         supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
    for f in r.get("files", []):
        if f["mimeType"] == ATALHO_MIME:
            det = f.get("shortcutDetails", {})
            if det.get("targetMimeType") == PASTA_MIME:
                return det["targetId"]
            continue
        return f["id"]
    return None


def pasta_id(caminho: str) -> str:
    """'A/B/C' dentro do Meu Drive -> id da pasta C (cria o que faltar)."""
    caminho = caminho.replace("\\", "/").strip("/")
    if caminho in _cache_pastas:
        return _cache_pastas[caminho]
    svc = _svc()
    atual = "root"
    for parte in [p for p in caminho.split("/") if p.strip()]:
        achado = _filho(svc, atual, parte, pasta=True)
        if not achado:
            print(f"   [DRIVE] criando pasta '{parte}'")
            achado = svc.files().create(
                body={"name": parte, "mimeType": PASTA_MIME, "parents": [atual]},
                fields="id", supportsAllDrives=True).execute()["id"]
        atual = achado
    _cache_pastas[caminho] = atual
    return atual


def enviar_para_drive(arquivo, caminho_pasta: str, tentativas: int = 4) -> str:
    """Envia/atualiza 'arquivo' dentro de 'Meu Drive/<caminho_pasta>'. Retorna o id do arquivo."""
    from googleapiclient.http import MediaFileUpload

    arquivo = Path(arquivo)
    if not arquivo.exists() or arquivo.stat().st_size == 0:
        raise ValueError(f"arquivo vazio ou inexistente: {arquivo}")

    ultimo_erro = None
    for n in range(1, tentativas + 1):
        try:
            svc = _svc()
            pai = pasta_id(caminho_pasta)
            existente = _filho(svc, pai, arquivo.name, pasta=False)
            media = MediaFileUpload(str(arquivo), mimetype=XLSX_MIME, resumable=True,
                                    chunksize=16 * 1024 * 1024)
            if existente:
                req = svc.files().update(fileId=existente, media_body=media, fields="id",
                                         supportsAllDrives=True)
            else:
                req = svc.files().create(body={"name": arquivo.name, "parents": [pai]},
                                         media_body=media, fields="id", supportsAllDrives=True)
            resp = None
            while resp is None:
                _, resp = req.next_chunk()
            return resp["id"]
        except Exception as e:  # rede instavel, 5xx, cota momentanea...
            ultimo_erro = e
            print(f"   [DRIVE] tentativa {n}/{tentativas} falhou: {e}")
            time.sleep(10 * n)
    raise RuntimeError(f"nao consegui enviar {arquivo.name} ao Drive: {ultimo_erro}")


PLANILHA_MIME = "application/vnd.google-apps.spreadsheet"


def atualizar_planilha(arquivo, pasta_id: str, nome: str, tentativas: int = 4) -> str:
    """
    Grava o .xlsx DIRETO numa Planilha Google chamada 'nome' dentro da pasta 'pasta_id'
    (o Google converte no envio). Se a planilha ja existe, troca o conteudo dela (mesmo ID:
    Apps Script, dashboards e links continuam funcionando). Nao deixa .xlsx no Drive.
    """
    from googleapiclient.http import MediaIoBaseUpload

    arquivo = Path(arquivo)
    if not arquivo.exists() or arquivo.stat().st_size == 0:
        raise ValueError(f"arquivo vazio ou inexistente: {arquivo}")

    ultimo_erro = None
    for n in range(1, tentativas + 1):
        existente, inicio = None, None
        try:
            svc = _svc()
            q = (f"'{pasta_id}' in parents and name = '{_esc(nome)}' and trashed = false "
                 f"and mimeType = '{PLANILHA_MIME}'")
            achados = svc.files().list(q=q, fields="files(id)", orderBy="modifiedTime desc", pageSize=5,
                                       supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
            existente = (achados.get("files") or [{}])[0].get("id")
            inicio = time.time()
            with open(arquivo, "rb") as fh:   # fecha o arquivo no fim (no Windows, senao nao da para apagar)
                return _enviar(svc, fh, existente, pasta_id, nome, MediaIoBaseUpload)
        except Exception as e:
            # 17/12: BD_DF (8,7 mi de células) voltou HTTP 500 "The operation was successful, but there was an
            # error preparing the response" — o Google GRAVOU (modifiedTime 19:06), só a resposta falhou.
            # Confere a data da planilha antes de mandar tudo de novo.
            if existente and inicio and _gravou_depois(existente, inicio):
                print(f"   [DRIVE] {nome}: o Google respondeu erro ({str(e)[:60]}...), mas a planilha foi gravada")
                return existente
            ultimo_erro = e
            print(f"   [DRIVE] tentativa {n}/{tentativas} falhou: {e}")
            # 28/12: BACKLOG caiu 4x aqui (conexão parada ~50 min esperando o SRM): cada nova tentativa abre conexão nova
            global _servico
            _servico = None
            time.sleep(10 * n)
    raise RuntimeError(f"nao consegui gravar a planilha {nome}: {ultimo_erro}")


def planilha_existe(pasta_id: str, nome: str):
    """id da Planilha Google 'nome' na pasta (None se não existe)."""
    q = (f"'{pasta_id}' in parents and name = '{_esc(nome)}' and trashed = false "
         f"and mimeType = '{PLANILHA_MIME}'")
    # 21/12: SLA DF caiu aqui com "Broken pipe" (conexão parada ~15 min enquanto enxugava 548 mil linhas).
    # Tenta de novo com conexão nova.
    for n in range(1, 5):
        try:
            r = _svc().files().list(q=q, fields="files(id)", pageSize=1, supportsAllDrives=True,
                                    includeItemsFromAllDrives=True).execute()
            return (r.get("files") or [{}])[0].get("id")
        except Exception as e:
            if n == 4:
                raise
            print(f"   [DRIVE] procurar {nome}: tentativa {n}/4 falhou: {e}")
            global _servico
            _servico = None   # conexão nova
            time.sleep(5 * n)


def _gravou_depois(fid, inicio, espera=90):
    """True se a planilha 'fid' foi modificada depois de 'inicio' (epoch). Dá um tempo para o Google terminar."""
    import datetime as _dt
    for _ in range(3):
        try:
            m = _svc().files().get(fileId=fid, fields="modifiedTime", supportsAllDrives=True).execute()["modifiedTime"]
            if _dt.datetime.fromisoformat(m.replace("Z", "+00:00")).timestamp() >= inicio:
                return True
        except Exception:
            pass
        time.sleep(espera / 3)
    return False


def _enviar(svc, fh, existente, pasta_id, nome, MediaIoBaseUpload):
    media = MediaIoBaseUpload(fh, mimetype=XLSX_MIME, resumable=True, chunksize=16 * 1024 * 1024)
    if existente:
        req = svc.files().update(fileId=existente, media_body=media, fields="id", supportsAllDrives=True)
    else:
        req = svc.files().create(body={"name": nome, "parents": [pasta_id], "mimeType": PLANILHA_MIME},
                                 media_body=media, fields="id", supportsAllDrives=True)
    resp = None
    while resp is None:
        _, resp = req.next_chunk()
    return resp["id"]


if __name__ == "__main__":
    # teste rapido:  python drive_api.py  arquivo.xlsx  "Pasta/Subpasta"
    import sys
    if len(sys.argv) != 3:
        sys.exit('uso: python drive_api.py ARQUIVO "Pasta/Subpasta"')
    print("ok, id =", enviar_para_drive(sys.argv[1], sys.argv[2]))
