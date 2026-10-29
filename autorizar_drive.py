# -*- coding: utf-8 -*-
"""
autorizar_drive.py - RODAR UMA VEZ NO NOTEBOOK.

Abre o navegador para voce autorizar o robo a gravar no SEU Google Drive
e salva a autorizacao em token_drive.json (nesta pasta).
Depois confere se as pastas de destino existem no Meu Drive.

Precisa do client_secret.json (baixado do Google Cloud - veja o LEIA-ME, passo 3).
"""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
CLIENT = AQUI / "client_secret.json"
TOKEN = AQUI / "token_drive.json"
SCOPES = ["https://www.googleapis.com/auth/drive"]
PASTAS = [
    "1. SLA_AC_DF_GO_MS_MT_RO_TO/3. BD_GO/Bases Consolidadas",
    "2 . BACKLOG_AC_DF_GO_MS_MT_RO_TO/Bases Consolidadas",
]

try:
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build
except ImportError:
    sys.exit("Faltam bibliotecas. Rode:\n  python -m pip install google-auth-oauthlib google-api-python-client")

if not CLIENT.exists():
    sys.exit(f"Nao achei {CLIENT}.\nBaixe o JSON do cliente OAuth (tipo 'App para computador') "
             f"e salve com esse nome nesta pasta.")

print("Abrindo o navegador... entre com a conta Google DONA do Drive e clique em Permitir.")
print("(Se aparecer 'O Google nao verificou este app': Avancado > Acessar ... (nao seguro). "
      "O app e seu, e so voce usa.)\n")
flow = InstalledAppFlow.from_client_secrets_file(str(CLIENT), SCOPES)
cred = flow.run_local_server(port=0, prompt="consent", access_type="offline")
if not cred.refresh_token:
    sys.exit("O Google nao devolveu o refresh_token. Rode de novo.")
TOKEN.write_text(cred.to_json(), encoding="utf-8")
print(f"\n[OK] Autorizacao salva em {TOKEN}")

svc = build("drive", "v3", credentials=cred, cache_discovery=False)
eu = svc.about().get(fields="user(emailAddress)").execute()["user"]["emailAddress"]
print(f"[OK] Conectado ao Drive de: {eu}\n")

def acha(pai, nome):
    nome_q = nome.replace("\\", "\\\\").replace("'", "\\'")
    r = svc.files().list(q=f"'{pai}' in parents and name = '{nome_q}' and trashed = false and "
                           f"(mimeType = 'application/vnd.google-apps.folder' or "
                           f"mimeType = 'application/vnd.google-apps.shortcut')",
                         fields="files(id,mimeType,shortcutDetails)",
                         supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get("files", [])
    for f in r:
        if f["mimeType"].endswith("shortcut"):
            det = f.get("shortcutDetails", {})
            if det.get("targetMimeType", "").endswith("folder"):
                return det["targetId"]
        else:
            return f["id"]
    return None

tudo_ok = True
for caminho in PASTAS:
    atual = "root"
    for parte in caminho.split("/"):
        atual = acha(atual, parte)
        if not atual:
            break
    if atual:
        print(f"[OK]    Meu Drive/{caminho}")
    else:
        tudo_ok = False
        print(f"[FALTA] Meu Drive/{caminho}   (o robo vai CRIAR essa pasta; confira se o nome esta certo)")

print("\nPronto." if tudo_ok else "\nConfira os nomes acima antes de seguir.")
input("\nENTER para fechar...")
