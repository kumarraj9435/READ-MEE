# 📋 Attendance System — QR Code + Dashboard (FREE LIFETIME)

## ✅ Features
- **QR Code Attendance** — Employee check-in/out via mobile browser
- **GPS Location Verification** — Only works within 100m of office
- **Performance Dashboard** — Employee sees their stats before marking attendance
- **Live Admin Dashboard** — Chart.js powered analytics
- **Half Day Detection** — Auto-detect late check-in (11:30 AM–2:00 PM) or early checkout (<5 PM)
- **Late/Early Alerts** — Visual warnings with exact time difference
- **Device Lock** — One device = one employee at a time
- **Auto-Refresh Reports** — Hourly trigger updates all sheets
- **Monthly Master + Summary** — Detailed color-coded spreadsheet reports

## 💰 Cost: FREE LIFETIME
This runs on **Google Apps Script** — completely free, no hosting, no domain, no server needed. Google provides:
- Free hosting on Google's servers
- Free HTTPS URL
- Free 6 million daily API calls
- Free Google Sheets as database

---

## 🚀 SETUP GUIDE (5 Minutes)

### Step 1: Create Google Sheet
1. Go to [sheets.google.com](https://sheets.google.com)
2. Create a new spreadsheet
3. Copy the **Sheet ID** from the URL:
   ```
   https://docs.google.com/spreadsheets/d/SHEET_ID_IS_HERE/edit
   ```

### Step 2: Create Required Sheets (Tabs)
Create these 3 tabs in your spreadsheet:

#### Tab 1: `Employees Code List`
| Column A | Column B | Column C | Column D | Column E | Column F | Column G |
|----------|----------|----------|----------|----------|----------|----------|
| Name | (any) | Employee Code | Unique Code | Email | Department | Designation |

#### Tab 2: `Attendance`
(Leave empty — system fills this automatically)

#### Tab 3: `Holidays Unigen`
| Column A | Column B |
|----------|----------|
| Date (dd-MM-yyyy) | Holiday Name |

### Step 3: Open Script Editor
1. In your Google Sheet, go to **Extensions → Apps Script**
2. Delete any existing code in `Code.gs`
3. Copy-paste the contents of `Code.gs` from this repo
4. Create new file `DashboardHTML.gs` → paste from this repo
5. Create new file `AttendanceHTML.gs` → paste from this repo

### Step 4: Update Config
In `Code.gs`, update these lines at the top:
```javascript
const SHEET_ID   = "YOUR_SHEET_ID_HERE";
const OFFICE_LAT = 28.6812156;   // Your office latitude
const OFFICE_LNG = 77.017456;    // Your office longitude
const ALLOWED_RADIUS_METERS = 100; // Allowed radius in meters
```

### Step 5: Deploy as Web App
1. Click **Deploy → New deployment**
2. Select type: **Web app**
3. Settings:
   - Description: `Attendance App v4`
   - Execute as: **Me**
   - Who has access: **Anyone**
4. Click **Deploy**
5. Copy the Web App URL → this is your attendance app!

### Step 6: Create QR Code
1. Go to [qr-code-generator.com](https://www.qr-code-generator.com/)
2. Paste your Web App URL
3. Download the QR code
4. Print and place at office entrance

---

## 📱 How to Use

### For Employees:
1. Scan QR code at office entrance
2. Enter last 2 digits of employee code
3. See performance dashboard (attendance %, late count, etc.)
4. Tap "Attendance Lagao" to check-in
5. Same process for check-out

### For Admin:
- Open `YOUR_URL?page=dashboard` for live analytics
- Use spreadsheet menu: **📋 Attendance Tools** for reports
- Enable auto-refresh for hourly report updates

---

## ⏰ Timing Rules

| Rule | Time | Result |
|------|------|--------|
| Late Check-in | After 10:20 AM | Marked Late |
| Half Day (CI) | 11:30 AM – 2:00 PM | Half Day |
| Half Day (CO) | Before 5:00 PM | Half Day |
| Early Checkout | Before 6:30 PM | Marked Early |

---

## 📂 File Structure
```
Code.gs           — Main logic (attendance, reports, API, helpers)
DashboardHTML.gs  — Admin dashboard HTML/CSS/JS
AttendanceHTML.gs — Employee attendance app HTML/CSS/JS (with Performance screen)
```

---

## 🔧 Customization

### Change Office Location:
```javascript
const OFFICE_LAT = YOUR_LATITUDE;
const OFFICE_LNG = YOUR_LONGITUDE;
```

### Change Timing Rules:
```javascript
const LATE_CHECKIN_HOUR = 10;
const LATE_CHECKIN_MIN  = 20;  // Change to your office time
```

### Increase GPS Radius:
```javascript
const ALLOWED_RADIUS_METERS = 200; // Increase if needed
```

---

## 🌐 Make it Feel Like an App (PWA)

### On Android:
1. Open the Web App URL in Chrome
2. Tap 3-dot menu → "Add to Home Screen"
3. Now it opens full-screen like a real app!

### On iPhone:
1. Open in Safari
2. Tap Share button → "Add to Home Screen"
3. Works like a native app!

---

## 📊 Reports Generated
- **Master Sheet** — Day-by-day IN/OUT for each employee
- **Summary Sheet** — Monthly totals with color coding
- **Enhanced Summary** — Half day breakdown + performance trends

---

## ❓ FAQ

**Q: Is there any limit?**
A: Google Apps Script allows ~6 million daily executions. For normal office (50-100 employees), you'll never hit the limit.

**Q: Is data safe?**
A: Yes! Data is in YOUR Google Sheet. Only you have access. The web app only runs functions you define.

**Q: Can I use multiple offices?**
A: Yes! Deploy separate copies with different GPS coordinates, or modify the code to support multiple locations.

**Q: Does it work offline?**
A: No, internet connection is required for GPS + Google Sheets access.

---

## 📜 License
Free to use. Modify as needed for your organization.
