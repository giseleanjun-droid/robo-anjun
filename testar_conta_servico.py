# Confere se a conta de servico enxerga as planilhas BD_* das 2 pastas "Bases Consolidadas".
import os
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
os.environ["DRIVE_TOKEN"] = str(AQUI / "conta_servico.json")
sys.path.insert(0, str(AQUI / "robo"))
import drive_api  # noqa: E402

PASTAS = [("1TbyGzripz0UWUOeLjuy0qbyVToOt3uyi", "SLA"), ("1e4QlZxBpgg-Oh4nd6-jKnBJDbwMn4Xry", "BACKLOG")]
svc = drive_api._svc()
ok = True
for pasta, nome in PASTAS:
    try:
        achados = svc.files().list(q=f"'{pasta}' in parents and trashed = false and name contains 'BD_'",
                                   fields="files(name)", supportsAllDrives=True,
                                   includeItemsFromAllDrives=True).execute().get("files", [])
    except Exception as e:
        achados = []
        print(f"   erro: {e}")
    print(f"{'[OK]   ' if achados else '[FALTA]'} pasta {nome}: {len(achados)} planilha(s) BD visivel(is)")
    ok = ok and bool(achados)
sys.exit(0 if ok else 1)
