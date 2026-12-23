# O‘zbek alifbosi Word makrosi | Uzbek Latin alphabet converter for Microsoft Word

Microsoft Word hujjatlaridagi eski o‘zbek lotin yozuvini yangi alifboga o‘tkazish va qaytarish uchun VBA makrosi. **Convert Oʻ/Gʻ/Sh/Ch ↔ Ö/Ğ/Ş/Ç in Word documents**, using the active document's text ranges.

[Faylni yuklab olish / Download word-macro.bas](https://github.com/ja7eg/uz-alifbo-word/raw/refs/heads/main/word-macro.bas) · [ZIP](https://github.com/ja7eg/uz-alifbo-word/archive/refs/heads/main.zip)

## 2027-yildagi alifbo o‘zgarishi / 2027 Uzbek alphabet reform

O‘zbekistonning [2026-yil 21-oktabrdagi O‘RQ–1184-son Qonuni](https://lex.uz/uz/docs/8548754) lotin alifbosiga o‘zgartirish kiritadi. [My.gov.uz rasmiy izohi](https://my.gov.uz/uz/news/772fd9f1-3bfc-4be3-9b1b-049445379b87) bo‘yicha kuchga kirish sanasi 2027-yil 22-aprel. Bu mustaqil dasturiy vosita, rasmiy davlat xizmati emas; eski rasmiy hujjatlar avtomatik ravishda kuchini yo‘qotmaydi.

| Eski / Old | Yangi / New | Misol |
| --- | --- | --- |
| Oʻ / oʻ | Ö / ö | Oʻzbekiston → Özbekiston |
| Gʻ / gʻ | Ğ / ğ | Gʻolib → Ğolib |
| Sh / sh | Ş / ş | Shahar → Şahar |
| Ch / ch | Ç / ç | Chiroyli → Çiroyli |

## Imkoniyatlari / Features

- Word'ning asosiy matni, sarlavha, pastki qism, izoh va boshqa StoryRanges bo‘limlarini aylanadi.
- Apostrofning turli Unicode shakllarini tanib, maʼno va Isʼhoq kabi tutuq belgili ajralmalarni saqlashga mo‘ljallangan.
- Word Find/Replace usulidan foydalanadi, mavjud formatlashni imkon qadar saqlaydi.
- Ishlaydigan muhit: Microsoft Word desktop, VBA.

## O‘rnatish va ishlatish / Quick start

1. Hujjatning zaxira nusxasini yarating.
2. Word’da Alt+F11 → File → Import File… → `word-macro.bas`.
3. Alt+F8 orqali `Eski_dan_Yangiga_Word` yoki `Yangidan_Eskiga_Word` ni tanlang.
4. Natijani tekshirib, alohida nusxada saqlang.

## FAQ

**Word hujjatida O‘, G‘, Sh va Ch harflarini qanday ommaviy almashtiraman?** Yuqoridagi VBA modulini import qilib, yo‘nalishni tanlang.

**Word Online’da ishlaydimi?** Bu VBA moduli desktop Word uchun; brauzerda [web konverter](https://ja7eg.github.io/uz-alifbo-web/) dan foydalanish mumkin.

**Hujjat formatlari va URL'lar saqlanadimi?** Makro Word matn diapazonlarini o‘zgartiradi, lekin URL/email uchun alohida himoya yo‘q. Murakkab format, chet tilidagi so‘zlar va URL'larni tekshiring. UTF-8 manba saqlangan, VBA muharririda importdan so‘ng belgilar to‘g‘ri ko‘rinishini tekshiring. Desktop Word’da jonli sinov bu importda amalga oshirilmagan.

## Boshqa variantlar / Related projects

- [Microsoft Word VBA](https://github.com/ja7eg/uz-alifbo-word)
- [Microsoft Excel VBA](https://github.com/ja7eg/uz-alifbo-excel)
- [Google Docs / Sheets Apps Script](https://github.com/ja7eg/uz-alifbo-google-office)
- [Brauzer konverteri / Web converter](https://github.com/ja7eg/uz-alifbo-web)
- [Barcha vositalar / Office toolkit](https://github.com/ja7eg/uz-alifbo-office)
