# Free Google Sheet Reviews Setup (No Server Needed)

Follow these 4 quick steps once to connect your static website ([index.html](index.html)) to a free Google Sheet:

## Step 1: Create a Google Sheet
1. Go to [Google Sheets](https://sheets.google.com) and create a **Blank spreadsheet** (e.g., name it `Dr Urvi Website Reviews`).

## Step 2: Add the Google Apps Script
1. In your Google Sheet, click **Extensions → Apps Script**.
2. Delete any default `myFunction` code in `Code.gs`.
3. Copy the entire contents of `google-apps-script.gs` and paste it into `Code.gs`.
4. Click the **Save** icon (or `Ctrl + S`).

## Step 3: Deploy as a Web App
1. Click **Deploy → New deployment**.
2. Click the gear icon next to **Select type** and choose **Web app**.
3. Set:
   - **Description:** `Website Reviews API`
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
4. Click **Deploy** → **Authorize access** → choose your Google account → click **Advanced → Go to ... (unsafe) → Allow** (standard Google prompt for your own personal Apps Script).
5. Copy the **Web app URL** (looks like `https://script.google.com/macros/s/AKfycb.../exec`).

## Step 4: Connect to Your Website HTML
1. Open `index.html`.
2. Find the line:
   ```js
   const GOOGLE_SHEET_API_URL = '';
   ```
3. Paste your Web app URL inside the quotes:
   ```js
   const GOOGLE_SHEET_API_URL = 'https://script.google.com/macros/s/YOUR_SCRIPT_ID/exec';
   ```
4. Save the file! You can now host `index.html` (renamed to `index.html` if needed) + your `.png` images on any free static host (Netlify Drop, GitHub Pages, Vercel, Cloudflare Pages).

## How to Approve / Reject Reviews (From Phone or Laptop)
- Whenever a patient submits a review on the website, a new row appears in the `Reviews` tab with `status = pending`.
- Open the Google Sheet (even from the Google Sheets mobile app) and change `pending` to **`approved`** (or **`rejected`**).
- Approved reviews automatically appear on the website for all visitors!
