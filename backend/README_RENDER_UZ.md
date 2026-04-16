# Render backend sozlamasi

## Render Blueprint ishlatish
Repo root'da `render.yaml` bor. Eng oson usul:
1. Render > **New +** > **Blueprint**
2. GitHub repo'ni ulang
3. `BOT_TOKEN`, `ADMIN_CHAT_IDS`, `FRONTEND_ORIGINS` qiymatlarini kiriting
4. Deploy tugashini kuting

## Manual Web Service ishlatish
Agar Blueprint o'rniga qo'lda ochsangiz:
- Runtime: `Python`
- Root Directory: `fixed_xodim_form_project/backend`
- Build Command: `pip install -r requirements.txt`
- Start Command: `gunicorn app:app`
- Health Check Path: `/api/health`

### Environment Variables
- `PYTHON_VERSION=3.13.5`
- `BOT_TOKEN=...`
- `ADMIN_CHAT_IDS=6140962854,1999009002`
- `FRONTEND_ORIGINS=https://your-frontend.netlify.app`
- `EXCEL_FILE_NAME=xodimlar.xlsx`
- `DATA_DIR=/opt/render/project/src/fixed_xodim_form_project/backend/data`

## Eslatma
Free Render'da bu `DATA_DIR` ham ephemeral bo'ladi. Doimiy saqlash uchun persistent disk yoki tashqi database kerak.
