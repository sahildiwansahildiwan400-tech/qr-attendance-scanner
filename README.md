# QR Attendance Scanner (Google Lens Ready)

Yeh ek complete **QR Code Attendance Scanner** hai jisme:
- Log **Google Lens / Phone Camera** se QR Code scan karenge
- Mobile par form khulega: **Name** + **Domain** + **Submit**
- Submit karte hi aapke paas **Excel jesi live list** mein turant naam aa jayega
- Ek click mein **Excel (`.xlsx`)** aur **CSV (`.csv`)** download kar sakte hain

## Kaise Start Karein (Easy Way)

1. **`START.bat`** file par double-click karein (ya terminal mein `npm start` run karein).
2. Browser mein dashboard khul jayega: `http://localhost:3000`
3. Dashboard par jo **QR Code** dikh raha hai, usko phone ke **Google Lens** se scan karein.
   > **Note:** Local mode mein aapka laptop/PC aur phone **ek hi Wi-Fi / Mobile Hotspot** par hone chahiye.

## Har Jagah (4G / 5G / Kisi Bhi Internet) Se Scan Karne Ke Liye

Do easy options hain:

### Option A: Live Public Link (Cloudflare Tunnel - Free, 1 minute)
Agar `cloudflared` install ho to alag terminal mein run karein:
```bash
cloudflared tunnel --url http://localhost:3000
```
Jo `https://....trycloudflare.com` link mile, usko Dashboard ke **Settings → Public / Custom URL** mein paste karein aur Save karein. QR code apne aap public link ke liye update ho jayega!

### Option B: Google Sheets Sync (Automatic Online Excel)
`google-sheets-script.js` file mein diye gaye steps follow karke apni Google Sheet connect karein. Har submission aapki Google Sheet mein bhi automatically add ho jayega!

## Files
- `server.js` — Backend server, QR generator, Excel `.xlsx` & CSV export
- `public/index.html` — Excel-like live Admin Dashboard + QR Poster
- `public/attend.html` — Mobile-first Attendance Form (Google Lens scan page)
- `data/attendance.json` — Permanent saved attendance data
- `data/attendance.csv` — Auto-updated CSV file (Excel-compatible)
- `google-sheets-script.js` — Optional Google Sheets Apps Script
- `START.bat` — Double-click launcher (Windows)
