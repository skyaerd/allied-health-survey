# Allied Health Survey — Chapter 4 app

`app.py` is a Streamlit app for encoding the paper questionnaires and producing the Chapter 4 tables
(SOP 1–4) for the Saint John School allied health study.

## Run it on the laptop (recommended)

Open PowerShell in this folder.

First time only:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Every time:

```powershell
.\.venv\Scripts\python.exe -m streamlit run app.py
```

The terminal prints a **Network URL**. Groupmates open that URL on their phones while connected to
the same network.

### Using the laptop's hotspot

1. Windows Settings → Network & internet → Mobile hotspot → On. Groupmates join it.
2. Start the app. On the hotspot the URL is usually `http://192.168.137.1:8501`.
3. If phones can't open it, allow port 8501 through Windows Firewall (run PowerShell as administrator once):

```powershell
New-NetFirewallRule -DisplayName "Streamlit 8501" -Direction Inbound -Protocol TCP -LocalPort 8501 -Action Allow -Profile Private,Public
```

Remove that rule after the study with:

```powershell
Remove-NetFirewallRule -DisplayName "Streamlit 8501"
```

Never share the "External URL" line the terminal also prints.

### Passcode (recommended)

Create `.streamlit/secrets.toml` containing one line, `passcode = "your-group-passcode"`. Everyone then
types it before seeing the data.

## Where the data lives

- `research.db`: the database. Every save goes straight to disk.
- `backups/`: a CSV copy written automatically after every change (newest 40 kept).
- The Responses tab can also download a CSV or the database file. Copy one to Google Drive or a
  flash drive at the end of each encoding day.

## Online, without the laptop

See [DEPLOY.md](DEPLOY.md). It puts the app on Streamlit Community Cloud with responses stored in a
Google Sheet, so groupmates can encode from anywhere with internet.
