# Xodimlar anketasi — serversiz variant

Bu loyiha faqat frontend bilan ishlaydi.

## Qanday ishlaydi
- Forma brauzerda ochiladi.
- `Yuborish` bosilganda brauzer Excel fayl yaratadi.
- O'sha Excel to'g'ridan-to'g'ri Telegram bot orqali adminga yuboriladi.
- Botda hech qanday tugma chiqmaydi.

## Muhim cheklov
Bu serversiz variantda **umumiy bitta Excel hamma foydalanuvchi uchun markaziy holda saqlanmaydi**.
Sababi ma'lumotlar `localStorage` da, ya'ni aynan shu qurilma / shu brauzer ichida jamlanadi.

Masalan:
- 1-telefon yuborsa — o'sha telefonning ichidagi Excel tarixi ketadi
- 2-telefon yuborsa — boshqa telefonning o'z tarixi bilan alohida ketadi

Agar hamma foydalanuvchi ma'lumoti har doim bitta umumiy Excelda jamlanishi kerak bo'lsa, backend kerak bo'ladi.

## Ishga tushirish
1. Papkani oching.
2. `index.html` ni brauzerda oching.
3. Yoki Netlifyga frontend sifatida yuklang.

## Konfiguratsiya
`config.js` ichida:
- `botToken`
- `adminChatId`
- `fileName`

yozilgan bo'ladi.

## Eslatma
Admin Telegramda botni kamida bir marta `Start` qilgan bo'lishi kerak. Aks holda Telegram file yuborishni rad etadi.


Yangilanish: Filiallar ro'yxatidan 1, 2, 3 kabi raqamlar olib tashlandi.
