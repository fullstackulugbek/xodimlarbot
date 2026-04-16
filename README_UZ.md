# Xodimlar anketasi — backendli tayyor variant

Bu versiyada har bir foydalanuvchi ma'lumoti **backendga** boradi, serverda saqlanadi va **bitta umumiy Excel** fayl yangilanib boradi.

## Nima o'zgardi
- `localStorage` ga bog'liq ishlash olib tashlandi.
- Telegram bot tokeni frontenddan olib tashlandi.
- Har submitda serverdagi `submissions.json` yangilanadi.
- Shu yozuvlar asosida `xodimlar.xlsx` qayta yaratiladi.
- Yangilangan Excel adminlarga Telegram orqali yuboriladi.
- `/api/export` orqali umumiy Excelni yuklab olish mumkin.

## Papkalar
- `frontend/` — Netlify yoki oddiy hostingga qo'yiladigan qism
- `backend/` — Flask server

## Lokal ishga tushirish (Windows)
### 1) Backend
- `start_backend.bat` ni ishga tushiring
- birinchi marta kerakli kutubxonalar o'rnatiladi
- backend odatda `http://127.0.0.1:5000` da ishga tushadi

### 2) Frontend
- `start_frontend.bat` ni ishga tushiring
- brauzerda `http://127.0.0.1:5500/frontend/index.html` ni oching

## Backend sozlamalari
`backend/.env.example` ni nusxa qilib `.env` qiling va quyidagilarni yozing:
- `BOT_TOKEN`
- `ADMIN_CHAT_IDS`
- `FRONTEND_ORIGINS`

Misol:
```env
BOT_TOKEN=123456:ABC
ADMIN_CHAT_IDS=6140962854,1999009002
FRONTEND_ORIGINS=http://127.0.0.1:5500,https://your-site.netlify.app
```

## Frontend sozlamasi
`frontend/config.js` ichida backend manzilini yozing:
```js
window.APP_CONFIG = {
  apiBaseUrl: 'http://127.0.0.1:5000'
};
```
Deploy qilganda masalan:
```js
window.APP_CONFIG = {
  apiBaseUrl: 'https://your-backend.up.railway.app'
};
```

## Railway + Netlify
### Backend (Railway)
- `backend/` papkani GitHub ga joylang
- Railway ga ulang
- Environment Variables ga `.env` dagi qiymatlarni kiriting
- start command kerak emas, `Procfile` bor

### Frontend (Netlify)
- `frontend/` papkani Netlify ga yuklang
- `config.js` ichida `apiBaseUrl` ni Railway linkiga almashtiring

## API lar
- `GET /api/health` — server ishlayotganini tekshiradi
- `GET /api/stats` — jami yozuvlar soni
- `GET /api/export` — umumiy Excelni yuklab beradi
- `POST /api/submit` — forma yuboradi

## Muhim eslatma
Telegram bot adminlarga fayl yuborishi uchun adminlar botga kamida bir marta `/start` yuborgan bo'lishi kerak.

## Render uchun tayyorlash
Ushbu loyiha Render uchun moslandi:
- `render.yaml` qo'shildi
- `backend/.python-version` qo'shildi
- `backend/.env` repodan olib tashlandi va `backend/.env.example` qo'shildi
- `FRONTEND_ORIGINS` qiymatlaridagi oxirgi `/` avtomatik olib tashlanadi
- `DATA_DIR` environment variable qo'llab-quvvatlanadi

### Render'da deploy qilish
1. GitHub repo'ga shu papkani push qiling.
2. Render Dashboard > **New +** > **Blueprint** ni bosing.
3. GitHub repo'ni tanlang. Render `render.yaml` ni o'qiydi.
4. Birinchi deployda quyidagi secretlar so'raladi:
   - `BOT_TOKEN`
   - `ADMIN_CHAT_IDS`
   - `FRONTEND_ORIGINS`
5. Deploy bo'lgach backend URL olasiz, masalan `https://xodimlarbot-backend.onrender.com`.
6. Shu URL ni `frontend/config.js` ichidagi `apiBaseUrl` ga yozing.

### Muhim
Render free web service'larda lokal fayl tizimi doimiy emas. `submissions.json` va `xodimlar.xlsx` vaqt o'tib yoki redeploydan keyin yo'qolishi mumkin. Doimiy saqlash kerak bo'lsa, Render persistent disk (pullik) yoki Postgres/Supabase ishlating.
