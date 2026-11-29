# Kuch musobaqasi sayti

Turnik tortilish, blin ushlab turish va espander siqish musobaqasi uchun sayt. Bir nechta telefon bir vaqtda ishlaydi. Hamma ma'lumot Google Sheetga yoziladi. Claude kerak emas.

**Fayllar:**
- `index.html`: saytning o'zi. Serveringizga yuklaysiz.
- `Code.gs`: Google Sheetga qo'yiladigan skript. U saytning "serveri" bo'lib ishlaydi.

Natijalar yoziladigan Sheet: [Musobaqa natijalari 29.11.2026](https://docs.google.com/spreadsheets/d/1CIJQ7QttRyI_DvAf2T0tuu4YeKCl3CtkY5yvXET02d0/edit)

## 1. Skriptni Google Sheetga qo'shish

Buni kompyuterda qilish qulay. Telefonda Apps Script yaxshi ochilmaydi.

1. Yuqoridagi Google Sheetni oching.
2. Menyudan **Kengaytmalar (Extensions) → Apps Script**ni tanlang.
3. Ochilgan oynadagi bor kodni o'chiring. O'rniga `Code.gs` faylining hammasini qo'yib, saqlang (💾).
4. Fayl boshidagi `var PIN = "2026";` qatorida **2026** o'rniga o'z kodingizni yozing. Shu kodni hakamlarga aytasiz.
5. **Deploy → New deployment**ni bosing. Tishli g'ildirak orqali **Web app** turini tanlang:
   - Execute as: **Me**
   - Who has access: **Anyone**

   Keyin **Deploy**ni bosing.
6. Google ruxsat so'raydi. **Authorize access**ni bosib, akkauntingizni tanlang.
   - "Google hasn't verified this app" chiqsa: **Advanced → Go to … (unsafe) → Allow**. Bu o'zingiz qo'ygan skript.
7. Chiqqan **Web app URL** manzilini nusxalang. U `https://script.google.com/macros/s/…/exec` ko'rinishida bo'ladi.

## 2. Saytni sozlash va serverga qo'yish

1. `index.html`ni matn muharririda oching va quyidagi qatorni toping:
   ```js
   var API_URL = window.MUSOBAQA_API || "";
   ```
2. Oxiridagi qo'shtirnoq ichiga 7-qadamdagi manzilni qo'ying:
   ```js
   var API_URL = window.MUSOBAQA_API || "https://script.google.com/macros/s/…/exec";
   ```
3. Faylni serverga yuklang, masalan `public_html/musobaqa/index.html`. Serveringiz bo'lmasa, GitHub Pages yoki Netlify kabi bepul joyga ham qo'yish mumkin.

## 3. Tekshirish

1. Saytni oching, ism va kirish kodini yozib **Kirish**ni bosing.
2. Tepada "Hammasi Google Sheetda saqlangan" yozuvi chiqsa, sayt ishlayapti.
3. Bitta sinov natijasini qo'shing. U Google Sheetdagi **_natijalar** va **Turnik tortilish** varaqlarida paydo bo'lishi kerak.
4. Sinov natijasini saytda o'chiring.

Birinchi marta saqlaganingizda skript Google Formadan olingan 310 kishilik ro'yxatni **_ishtirokchilar** varag'iga o'zi yozadi.

## Google Sheetdagi varaqlar

| Varaq | Nima bor |
|---|---|
| Ro'yxat | Hamma ishtirokchi: mashqi, keldi yoki yo'q, natijasi. O'ng tomonda statistika. |
| Turnik tortilish, Blin ushlab turish, Espander siqish | O'rin bo'yicha saralangan natijalar. Teng natijalar sariq rangda. |
| _natijalar, _ishtirokchilar, _tarix | Saytning o'z ma'lumotlari. Ularni qo'lda o'zgartirmang. Ismdagi xatoni tuzatsangiz bo'ladi, sayt 1 daqiqa ichida yangilanadi. |

## Bilib qo'ying

- Sayt har 5 soniyada yangilanadi. Bir telefonda kiritilgan natija boshqalarida ham ko'rinadi.
- Internet uzilsa, kiritilganlar telefonda navbatda turadi. Aloqa tiklanishi bilan o'zi yuboriladi. Sahifa yopilsa ham yo'qolmaydi, shu telefonda qayta ochilganda yuboriladi.
- `Code.gs`ni keyin o'zgartirsangiz: **Deploy → Manage deployments → ✏️ → Version: New version → Deploy**. Manzil o'zgarmaydi.
- PIN kodni o'zgartirsangiz, hamma telefonlarda qayta kirish kerak bo'ladi.
