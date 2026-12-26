# Electionweb – Voter Search & Phone Entry (Gradio + Google Sheets)

A simple, mobile-friendly web app for the 138 - Madhugiri electoral roll data.

- **Search & Update tab**: search by name, relative's name, EPIC No, house number, village, part, serial, phone or JJM NO (case-insensitive, several words allowed). Filter by part, or tick **Missing phone only**. Tap a row to select that voter, type the **Phone Number** and/or **JJM NO**, and press **Save Phone / JJM to Sheet**. The app writes to the **All Voters** sheet and to the matching **Part NNN** sheet. Before writing, it checks the EPIC No (or Part + Serial + Name), so it never overwrites the wrong row, even if the sheet was re-sorted.
- **Add Voter tab**: adds a new voter to **All Voters** and to the matching **Part NNN** sheet.
- **Refresh from Sheet**: reloads the data from Google Sheets (for example after someone edits the Sheet directly). Searches use an in-memory copy, so they are instant and don't hit Google API limits.
- A stats bar shows total records, phone numbers filled and phone numbers remaining.

Columns used (the same in every data sheet):

    Part No | Section / Village | Serial No | EPIC No | Name | Relation Type | Relation Name | House Number | Age | Gender | JJM NO | Phone Number

Sheets in the workbook: Summary, All Voters, Part 119, Part 120, Part 134, Part 135, Part 141, Part 142, Part 143. The app reads **All Voters** (or the first sheet if that name is missing).

---

## Step 1 – Put the data into Google Sheets

1. Go to https://drive.google.com and click **New → File upload**. Upload the Excel file.
2. Open the uploaded file and choose **File → Save as Google Sheets**. A new Google Sheets file is created with all the same tabs.
3. Copy the Sheet's link from the address bar, for example
   https://docs.google.com/spreadsheets/d/1AbCdEf.../edit
   You can use the whole link or just the ID part (the long code between /d/ and /edit).

## Step 2 – Create a Google service account key (free)

1. Go to https://console.cloud.google.com and sign in. Create a project (any name, e.g. "electionweb").
2. Open **APIs & Services → Library**, search for **Google Sheets API** and click **Enable**.
3. Open **APIs & Services → Credentials → Create credentials → Service account**. Give it a name (e.g. "electionweb-app") and click **Done**. No roles are needed.
4. Click the new service account, open the **Keys** tab, then **Add key → Create new key → JSON → Create**. A .json file downloads. Keep it private.
5. Open the JSON file and copy the **client_email** value (it looks like electionweb-app@...iam.gserviceaccount.com).
6. Open your Google Sheet, click **Share**, paste that service account email, choose **Editor**, untick "Notify people", and click **Share**.

## Step 3 – Deploy on Hugging Face Spaces (no Git needed)

1. Create a free account at https://huggingface.co and go to https://huggingface.co/new-space
2. Enter a name (e.g. "electionweb"), choose **Gradio** as the SDK, pick the blank template, choose **Public** or **Private**, and click **Create Space**.
3. In the Space, open the **Files** tab → **+ Add file → Upload files**. Upload **app.py** and **requirements.txt**, then click **Commit changes to main**.
4. Open the Space's **Settings** and find **Variables and secrets**:
   - Click **New secret**. Name: GOOGLE_SERVICE_ACCOUNT_JSON. Value: the entire contents of the JSON key file (paste everything, including the opening and closing curly braces).
   - Click **New variable** (or secret). Name: GOOGLE_SHEET_ID. Value: your Sheet link or ID.
5. The Space rebuilds by itself. When it shows **Running**, open the app link (e.g. https://your-name-electionweb.hf.space). Phone numbers saved in the app appear in the Google Sheet straight away.

To update the app later, upload the new app.py again in the **Files** tab.

## Other ways to run it

- **Render / Railway**: create a Web Service with these files, set the build command to "pip install -r requirements.txt" and the start command to "python app.py". Add the same two environment variables. The app listens on the PORT environment variable.
- **Your own computer**: run "pip install -r requirements.txt", then "python app.py", and open http://localhost:7860

## Local test mode (no Google setup)

If GOOGLE_SHEET_ID or the service account key is missing, the app still starts and shows the banner
**"Setup needed: add GOOGLE_SHEET_ID and GOOGLE_SERVICE_ACCOUNT_JSON"**. If an .xlsx file (e.g. voters.xlsx) is in the same folder, the app uses it for reading and writing so you can try everything locally. On free hosts a local file is wiped whenever the app restarts, which is why Google Sheets is used as the database.

Instead of the GOOGLE_SERVICE_ACCOUNT_JSON secret, you can put the key file next to app.py as **service_account.json** (fine on your own computer; on hosted Spaces, use the secret).

## Note on access

Anyone who can open the app can edit phone numbers. If that matters, make the Hugging Face Space **Private**.
