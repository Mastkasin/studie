# HHC Studie Stats

[![Open Live Website](https://img.shields.io/badge/Open_Live_Website-38bdf8?style=for-the-badge&logo=githubpages&logoColor=0b1020)](https://mastkasin.github.io/studie)
[![License: GPL v3](https://img.shields.io/badge/License-GPLv3-blue.svg?style=for-the-badge)](https://www.github.com/mastkasin/studie/blob/main/LICENSE)

Live study hour and teacher absence leaderboard for **Heilig Hartcollege**, powered by GitHub Pages and Google Apps Script.

## Features

- **Period Switcher:** View statistics by **Day**, **Week**, **Month**, or **School Year**.
- **Class Leaderboard:** Ranks classes by total study hours.
- **Teacher Absences:** Tracks absent teachers by total hours and days.
- **Single-Day Records:** Highlights the highest study-hour days per class.
- **Study Room Breakdown:** Displays study locations (**Refter**, **OLC**, **Studio**, **Naar huis**, and specific classrooms like `A205`) both **per class** and **overall**.
- **Grade Overview:** Aggregates study hours per grade level.
- **Live Search & Filtering:** Instantly filter by class, teacher code, classroom, or date.
- **Automated Daily Sync:** Parses the daily Excel schedule into a Google Sheets log and serves cached JSON via a public Web App endpoint.

## Architecture

1. **Data Source & Sync (`Code.gs`):** A time-driven Google Apps Script trigger reads the daily schedule spreadsheet, converts `.xlsx` files temporarily via Drive API, parses class/teacher/room entries, and upserts them into the `Log` sheet.
2. **JSON API (`doGet`):** Aggregates the logged rows by period, caches the result with `CacheService`, and serves it as JSON.
3. **Frontend (`index.html`):** A static single-file dashboard hosted on GitHub Pages that fetches the live JSON endpoint and caches it locally in `localStorage` for instant loading.

## Setup

### 1. Google Sheets & Apps Script

1. Create a Google Sheet and open **Extensions → Apps Script**.
2. Enable the **Drive API** advanced service in Apps Script.
3. Paste `Code.gs` into the editor and save.
4. Go to **Project Settings → Script Properties** and add:
   - **Property:** `SOURCE_FILE_ID`
   - **Value:** Your source spreadsheet or Google Drive shortcut ID.
5. Set up a daily time-driven trigger for `syncDailyExcel`.
6. Deploy the script as a Web App (**Deploy → New deployment → Web app**):
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
7. Copy the generated **Web App `/exec` URL**.

### 2. GitHub Pages Frontend

1. Open `index.html` and set `API_URL` to your Apps Script `/exec` URL:
   ```javascript
   const API_URL = 'https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec';

2. Commit your changes and enable GitHub Pages in your repository settings.

## License
This project is licensed under the GNU General Public License v3.0, see the **LICENSE.md** file for details.
