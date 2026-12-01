"""
Builds .streamlit/secrets.toml from the Google service-account key you downloaded, so the key
never has to be retyped. Run it on the laptop:

    .venv\\Scripts\\python.exe make_secrets.py

It asks for the key file, the Google Sheet link and a group passcode, then writes
.streamlit/secrets.toml (which .gitignore keeps off GitHub). Open that file, copy everything,
and paste it into Streamlit Cloud -> your app -> Settings -> Secrets.
"""
import json
import sys
import tomllib
from pathlib import Path

HERE = Path(__file__).resolve().parent
OUT = HERE / ".streamlit" / "secrets.toml"
FIELDS = ["type", "project_id", "private_key_id", "private_key", "client_email", "client_id",
          "auth_uri", "token_uri", "auth_provider_x509_cert_url", "client_x509_cert_url"]


def ask(prompt: str, is_path: bool = False) -> str:
    value = input(prompt).strip()
    if is_path:  # Windows wraps dragged-in paths in quotes
        value = value.strip('"').strip("'")
    if not value:
        sys.exit("Nothing entered; stopped without writing anything.")
    return value


def main():
    key_path = Path(ask("1) Drag the downloaded Google key (.json) into this window, then press Enter:\n   ", is_path=True))
    try:
        key = json.loads(key_path.read_text(encoding="utf-8"))
    except Exception as e:
        sys.exit(f"Couldn't read that key file: {e}")
    if key.get("type") != "service_account" or "private_key" not in key:
        sys.exit("That file isn't a service-account key. In Google Cloud: IAM & Admin -> Service accounts -> Keys -> Add key -> JSON.")
    sheet = ask("2) Paste the Google Sheet's link (from the browser address bar):\n   ")
    if "docs.google.com/spreadsheets" not in sheet:
        sys.exit("That doesn't look like a Google Sheets link. It should start with https://docs.google.com/spreadsheets/")
    passcode = ask("3) Choose a group passcode (groupmates type this to open the app):\n   ")

    lines = [f"passcode = {json.dumps(passcode)}", "", "[gsheets]", f"spreadsheet = {json.dumps(sheet)}", "",
             "[gsheets.service_account]"]
    lines += [f"{k} = {json.dumps(key[k])}" for k in FIELDS if k in key]
    text = "\n".join(lines) + "\n"
    tomllib.loads(text)  # make sure Streamlit will be able to read it

    if OUT.exists() and input(f"{OUT} already exists. Replace it? (y/n) ").strip().lower() != "y":
        sys.exit("Stopped; the existing file was not changed.")
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text(text, encoding="utf-8")
    print(f"\nWrote {OUT}")
    print(f"Next: share the Google Sheet with {key['client_email']} as Editor (Share button in the sheet).")
    print("Then open secrets.toml, copy everything, and paste it into Streamlit Cloud -> Settings -> Secrets.")
    print("Delete the downloaded .json key afterwards, or keep it somewhere private. Never upload it.")


if __name__ == "__main__":
    main()
