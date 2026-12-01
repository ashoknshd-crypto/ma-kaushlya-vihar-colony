# ColonySheet — Colony Flat & Maintenance Register App

Google Sheets jaisa mobile + desktop app aapki colony ke **9 Blocks (`A, B, C, D, E, EWS, F, G, H` — 512 Flats)** ke liye, Excel sync aur 1-click WhatsApp sharing ke saath.

---

## Features
- **9 Excel Blocks Auto-Imported**: Aapki sabhi `.xlsx` files (`A`, `B`, `C`, `D`, `E`, `EWS`, `F`, `G`, `H`) automatically load hoti hain — D/E/F block ke swapped columns aur Hindi notes bhi sahi tarah preserve hote hain.
- **Google-Sheets-Style Inline Editing**:
  - Block Tabs (`All`, `A`, `B`, `C`, `D`, `E`, `EWS`, `F`, `G`, `H`)
  - Floor, Occupancy (`Owner`, `Renter Family`, `Bachelor`, `Vacant`), aur Maintenance (`Paid`, `Pending`) filters
  - Phone par **Cards View** aur Desktop/Tablet par **Frozen-Column Sheet View**
- **Admin PIN & View-Only WhatsApp Link**:
  - Default Admin PIN: **`1234`** (Settings mein badal sakte hain)
  - Colony WhatsApp group mein `?mode=view` link bhejein — log live status aur apna flat search kar sakte hain, lekin koi edit nahi kar sakta.
- **1-Click WhatsApp Reminders, Receipts & Excel Share**:
  - Har flat ke saamne **💬 WA** button — Owner ya Renter ke number par direct WhatsApp reminder/receipt (UPI ID aur live sheet link ke saath).
  - Block Summary / Pending List / `.xlsx` file direct WhatsApp par share karein.
- **Excel Import & Export**:
  - Kisi bhi block ya poori colony ka updated `.xlsx` kabhi bhi download ya re-import karein.

---

## 1. Windows PC par kaise chalayein
1. Folder mein **`Start_Colony_App.bat`** par double-click karein (ya terminal mein `python run.py` chalayein).
2. Browser mein `http://localhost:8080` khulega.
3. Top bar par aapka **Mobile Wi-Fi Link** (jaise `http://192.168.1.5:8080`) dikhega — same Wi-Fi par phone ke Chrome mein yeh link kholkar **"Add to Home Screen / Install App"** kar sakte hain.

---

## 2. WhatsApp par Live Link sabke liye Online kaise karein (Free Cloud Hosting)
Agar aap chahte hain ki colony ke log ghar ke bahar se bhi WhatsApp link khol sakein:
1. Is folder ko GitHub par upload karein (GitHub repository **Private** rakhein agar data private rakhna ho).
2. **Render.com** par free Web Service banayein (`render.yaml` already included hai):
   - Build Command: `pip install -r requirements.txt`
   - Start Command: `python run.py`
3. Deploy hone par jo `https://....onrender.com` link milega, use WhatsApp mein share karein aur Settings mein apna Admin PIN badal dein!

---

## 3. Android APK kaise banayein
Is project mein `android-app/` folder included hai jo WhatsApp intents aur `.xlsx` import/export support karta hai:
- **Cloud APK (Bina Android Studio install kiye):** Jab aap is project ko GitHub par push karenge, `.github/workflows/build-apk.yml` automatically **`ColonySheet-debug-apk`** (`app-debug.apk`) build karke GitHub Actions **Artifacts** mein de dega — bas download karke phone mein install karein!
- **Local APK:** Agar aapke PC par Android Studio / Android SDK installed hai, toh `android-app/` folder Android Studio mein kholkar **Build > Build APK(s)** chalayein.
