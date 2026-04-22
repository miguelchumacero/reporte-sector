"""
Script de autorización OAuth para Google Drive (solo correr una vez en local).

Genera un token.json con el refresh token necesario para subir reportes a Drive.
El token se renueva automáticamente; no necesitas repetir este proceso.

Uso:
    uv run python scripts/authorize_drive.py

Requisitos:
    - oauth_client.json en la raíz del proyecto (descargado de GCP Console)
    - google-auth-oauthlib instalado: uv pip install google-auth-oauthlib
"""

import json
import sys
from pathlib import Path

ROOT = Path(__file__).parent.parent

def main():
    try:
        from google_auth_oauthlib.flow import InstalledAppFlow
    except ImportError:
        print("Falta dependencia. Corre: uv pip install google-auth-oauthlib")
        sys.exit(1)

    client_file = ROOT / "oauth_client.json"
    if not client_file.exists():
        print(f"No se encontró {client_file}")
        print("Descarga el OAuth client JSON desde GCP Console y guárdalo como oauth_client.json")
        sys.exit(1)

    SCOPES = ["https://www.googleapis.com/auth/drive.file"]

    flow = InstalledAppFlow.from_client_secrets_file(str(client_file), SCOPES)
    creds = flow.run_local_server(port=0)

    token_file = ROOT / "drive_token.json"
    token_data = {
        "token": creds.token,
        "refresh_token": creds.refresh_token,
        "token_uri": creds.token_uri,
        "client_id": creds.client_id,
        "client_secret": creds.client_secret,
        "scopes": list(creds.scopes),
    }
    token_file.write_text(json.dumps(token_data, indent=2))
    print(f"\nToken guardado en: {token_file}")
    print("Ahora puedes usar Drive desde el backend sin volver a autenticarte.")

if __name__ == "__main__":
    main()
