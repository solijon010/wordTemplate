# Word tayyorlash

React + Vite asosidagi web ilova. Endi ikki xil Word shablon bilan ishlaydi:

- `template.docx` uchun 1-bo'lim (`Hududgaz` varianti)
- `template2.docx` uchun 2-bo'lim (`O'zbekiston Respublikasi...` varianti)

Har bir shablondagi kerakli matnlar input orqali almashtiriladi, preview ko'rsatiladi va tayyor `.docx` yuklab olinadi.

## Ishga tushirish

```bash
npm run dev
```

Keyin brauzerda terminal ko'rsatgan lokal URL ni oching.

## Tayyor buildni ochish

```bash
npm run build
node server.js
```

Keyin `http://localhost:4173` ni oching.

## Build

```bash
npm run build
```

## Eslatma

- Asosiy shablonlar `template.docx` va `template2.docx` o'zgarmaydi.
- Ishlaydigan nusxalar `public/template.docx` va `public/template2.docx` orqali servis qilinadi.
- DOCX almashtirish brauzerning o'zida bajariladi.
