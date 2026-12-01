# Put the app online (Streamlit Community Cloud + Google Sheets)

When you're done, groupmates open one link (like `https://allied-health-survey.streamlit.app`) from any
phone with internet, type the group passcode, and encode. Your laptop can be off. Responses are kept
in a Google Sheet, so the app sleeping or restarting never loses them.

Everything is free. It takes about 20 minutes. Use a **personal Gmail account**: school Google
accounts often block step 2.

---

## 1. Make the Google Sheet

1. Go to <https://sheets.google.com> and create a **blank** spreadsheet.
2. Name it, for example, `Allied Health Survey – responses`.
3. Leave it empty. The app creates a `responses` tab with the right header row the first time it connects.
4. Keep sharing **Restricted**. Never set it to "Anyone with the link"; it holds respondents' answers.

## 2. Make a Google "service account" (the app's own Google login)

1. Go to <https://console.cloud.google.com> and create a project (top bar → project picker → **New project**),
   for example `allied-health-survey`.
2. Search the top bar for **Google Sheets API** → **Enable**. Then do the same for **Google Drive API**.
3. Open **IAM & Admin → Service accounts → Create service account**. Name it `survey-app`, click
   **Create and continue**, skip the optional role step, then click **Done**.
4. Click the new service account → **Keys** tab → **Add key → Create new key → JSON → Create**.
   A `.json` file downloads. Treat it like a password.
5. Copy the service account's email (it ends in `iam.gserviceaccount.com`).

## 3. Share the sheet with the service account

In your Google Sheet: **Share** → paste that email → **Editor** → untick "Notify people" → **Share**.

## 4. Build the secrets file

Open PowerShell in this folder and run:

```powershell
.\.venv\Scripts\python.exe make_secrets.py
```

It asks for three things:

1. the downloaded key: drag the `.json` file into the window and press Enter,
2. the Google Sheet's link from your browser's address bar, and
3. a group passcode of your choice.

It writes `.streamlit/secrets.toml`. That file is listed in `.gitignore`, so it never goes to GitHub.
Afterwards, move the `.json` key somewhere private or delete it.

## 5. Try it on the laptop first

**If you already encoded responses on the laptop:** first open the app, go to **Responses → Backups**,
and download the CSV. Do this *before* running the app with the new secrets file.

Start the app as usual:

```powershell
.\.venv\Scripts\python.exe -m streamlit run app.py
```

The Help tab should say **Google Sheets**. Encode one test questionnaire and check that a row appears in
the sheet. Then delete the test response in the app.

If you downloaded a CSV above, bring those responses over with **Responses → Import responses**.

## 6. Put the code on GitHub

1. Sign in at <https://github.com> and click **New repository**.
2. Name it `allied-health-survey`, choose **Private**, and **don't** add a README. Click **Create repository**.
3. In PowerShell in this folder, run the following (replace `YOUR-USERNAME`):

```powershell
git remote add origin https://github.com/YOUR-USERNAME/allied-health-survey.git
```

```powershell
git push -u origin main
```

A browser window opens for you to sign in to GitHub the first time. The repository contains only code:
`research.db`, backups, CSVs, keys and `secrets.toml` are excluded by `.gitignore`.

## 7. Deploy on Streamlit Community Cloud

1. Go to <https://share.streamlit.io> and sign in with GitHub.
2. Click **Create app → Deploy a public app from GitHub**. Choose repository `allied-health-survey`,
   branch `main`, main file `app.py`. Pick an app URL, such as `allied-health-survey`.
3. Open **Advanced settings**:
   - Python version: **3.12**.
   - Secrets: open `.streamlit/secrets.toml` on the laptop, copy everything, and paste it into the box.
4. Click **Deploy**. The first build takes a few minutes.
5. Open the link, type the passcode, and check that the Help tab says **Google Sheets**.

## 8. Share it

Send groupmates the link and the passcode, separately if you can. That's all they need.

---

### Good to know

- **Sleeping:** a free app goes to sleep after a long stretch with no visitors. The first person to open
  it sees a "wake up" button, and it's ready in about a minute. Responses are safe in the sheet.
- **Saves never overwrite each other.** Each new response is added as its own row, even when several
  phones save at the same moment.
- **Backups:** in the Google Sheet, **File → Version history** restores any earlier state. You can also
  download a CSV from **Responses → Backups**.
- **Updating the app:** edit `app.py` on the laptop, then commit and push:

  ```powershell
  git commit -am "Describe the change"
  ```

  ```powershell
  git push
  ```

  Streamlit Cloud redeploys automatically.
- **Changing the passcode:** Streamlit Cloud → your app → **Settings → Secrets**, then edit the
  `passcode` line.
- **Back to laptop-only mode:** rename or delete `.streamlit/secrets.toml` on the laptop. The app then
  uses `research.db` again.
