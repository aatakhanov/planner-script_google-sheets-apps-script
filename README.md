# planner-script_google-sheets-apps-script
🎓 All-in-one Google Sheets life planner for university students — academics, finance, Islamic practices &amp; personal development (Uzbek Language)

### 📚 Asosiy
| Sheet | Tavsif |
|-------|--------|
| 📖 Ko'rsatma | Foydalanish bo'yicha to'liq qo'llanma |
| 📊 Dashboard | Umumiy statistika, progress, ogohlantirishlar |
| 🎯 Maqsadlar | 12 ta yillik maqsad |
| 📅 Yanvar — Dekabr | 12 ta oylik kunlik planner (soatlik jadval) |

### 🎓 Akademik
| Sheet | Tavsif |
|-------|--------|
| 📋 Dars jadvali | Haftalik doimiy jadval (soat × kun) |
| ⏰ Vazifalar | Deadline-lar — qolgan kun avtomatik, qizil ogohlantirish |
| 📝 Imtihonlar | Sana, tayyorgarlik %, baho |
| 🎓 GPA | Avtomatik GPA hisoblash |

### 💰 Moliya
| Sheet | Tavsif |
|-------|--------|
| 💰 Byudjet | Oylik daromad/xarajat + kunlik xarajatlar |
| 💵 Tejamkorlik | Jamg'arma maqsadi, progress bar |

### 🕌 Ma'naviy va shaxsiy
| Sheet | Tavsif |
|-------|--------|
| 🕌 Islom amallari | 5 vaqt namaz, Quron xatm, zikr, ro'za, sadaqa |
| ✅ Odatlar | 12 ta kunlik odat, oylik checkbox tracker |
| 🏋️ Fitness | Mashqlar, vazn, BMI (avtomatik) |
| 📚 Kitoblar | O'qilgan kitoblar tracker |
| 🧘 Reflection | Haftalik + oylik + yillik tahlil |

### 🚀 Rivojlanish
| Sheet | Tavsif |
|-------|--------|
| 💼 Kasbiy rivojlanish | Ko'nikmalar, kurslar, loyihalar, portfolio, CV |
| 🗣️ Til o'rganish | Tillar, lug'at (100 so'z), kunlik mashq |
| 📱 Ijtimoiy tarmoqlar | Kontent reja, posting jadvali, statistika |
| 📞 Kontaktlar | O'qituvchi, guruhdosh, favqulodda raqamlar |

## 🚀 O'rnatish (3 daqiqa)

### 1. Bo'sh Google Sheet yarating
Brauzerda **[sheets.new](https://sheets.new)** ni oching.

### 2. Apps Script-ni AYNAN shu sheet ichidan oching
Menyu: **Extensions → Apps Script**

> ⚠️ Eng muhim qadam! Skript aynan shu spreadsheet-ga bog'lanishi kerak.
> Aks holda `Service Spreadsheets failed` xatosi chiqadi.

### 3. Kodni joylashtiring
- Apps Script-dagi barcha matnni o'chiring
- [`Code.gs`](Code.gs) faylining **butun mazmunini** nusxalab joylashtiring
- **Ctrl+S** bilan saqlang

### 4. Sheet-ga qaytib, F5 bosing
Yuqorida yangi menyu paydo bo'ladi: **🎓 Planner**

### 5. Yarating

20+ sheet bo'lgani uchun **2 usul** bor:

**A usul — Bir marta (tavsiya etiladi):**
**🎓 Planner → 🚀 HAMMASINI YARATISH**

**B usul — Bosqichma-bosqich (agar A sekin bo'lsa):**
1. `1️⃣ Asosiy`
2. `2️⃣ Oylar: Yanvar—Iyun`
3. `3️⃣ Oylar: Iyul—Dekabr`
4. `4️⃣ Akademik`
5. `5️⃣ Tracker-lar`
6. `6️⃣ Rivojlanish`

Ruxsat so'rasa: **Advanced → Go to project (unsafe) → Allow**.

## 🎨 Interaktiv elementlar

- ✅ **Checkbox** — namaz, odatlar, sport, CV checklist
- 📋 **Dropdown** — baho, kategoriya, status, daraja, platforma
- 🔢 **Avtomatik formulalar** — GPA, BMI, qolgan kun, progress %, namaz %
- 🎨 **Conditional formatting**:
  - Dam olish kunlari — sariq
  - Deadline ≤ 3 kun — qizil
  - Muddati o'tgan — to'q qizil
  - Bajarilgan — yashil
- ❄️ **Freeze** — sarlavhalar doim ko'rinadi 
- 📊 **Progress bar** — tejamkorlik maqsadi uchun (▓▓▓░░)

## 🛠️ Xatosizlik kafolati

Bu versiyada barcha ma'lum muammolar bartaraf etilgan:
- ✅ Freeze + Merge ziddiyati yo'q (oylik/odatlar sarlavhasi merge qilinmaydi)
- ✅ Barcha formulalar `IFERROR` bilan himoyalangan
- ✅ `SUMPRODUCT` xatosi `N()` + `ISNUMBER()` bilan tuzatilgan
- ✅ Sana formulalari `DATE()` bilan (lokal-mustaqil)
- ✅ Formulalar vergul (`,`) bilan (Apps Script talabi)
- ✅ Node.js sintaksis tekshiruvidan o'tgan
- Hammasida interaktivlilik bor 

## 📱 Mobil
Google Sheets ilovasi orqali telefondan ham foydalaning:
[Android](https://play.google.com/store/apps/details?id=com.google.android.apps.docs.editors.sheets) · [iOS](https://apps.apple.com/app/google-sheets/id842849113)

---
*Alloh yor bo'lsin! Muvaffaqiyatli yil tilaymiz! 🎓🤲💪*
