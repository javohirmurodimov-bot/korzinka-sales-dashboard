# KORZINKA — Power BI Dashboard

Supermarket tarmog'i uchun savdo, assortiment va xodimlar tahlili (2023–2025).

> **O'quv loyihasi.** Korzinka'ning rasmiy hisoboti emas; data sintetik. Nom va logotip egasiga tegishli.
Hisobot `KORZINKA_TZ.docx` bo'yicha qurilgan: 3 sahifa (Overview · Products · Employees),
KPI card, line chart, Field Parameter, bookmark.

## Fayllar

| Joy | Nima bor |
|---|---|
| `powerbi/Korzinka_Dashboard_brend_v2.pbix` | Tayyor hisobot: brend dizayni, kategoriya va lavozim filtrlari |
| `powerbi/Korzinka_Dashboard.pbip` | Loyiha formati (model TMDL, hisobot PBIR), brend dizaynidan oldingi variant |
| `data/KORZINKA_Data1.xlsx` | Data (sintetik) |
| `scripts/` | `build_model.py`, `build_report.py`, `validate_report.py` (brend dizaynidan oldingi variant) |
| `analysis/` | `loyalty_anova.py` — loyalty bo'yicha ANOVA testi |

Data manzili `FaylYoli` parametrida turadi (Transform data → Manage parameters).
Boshqa kompyuterda ochilsa, shu parametrni yangilab Refresh qilinadi.

## Model (star schema)

Markazda `FactSotuv` (grain: bitta chekdagi bitta tovar qatori), atrofida `DimSana`, `DimDoken`,
`DimMahsulot`, `DimXodim`, `DimMijoz`. Barcha bog'lanishlar 1-ko'p, bir tomonlama.
`DimSana` — Mark as Date Table. Auto date/time o'chirilgan.

| Bog'lanish | Holat |
|---|---|
| DimSana[Sana] 1—* FactSotuv[Sana] | faol |
| DimDoken[DokenID] 1—* FactSotuv[DokenID] | faol |
| DimMahsulot[MahsulotID] 1—* FactSotuv[MahsulotID] | faol |
| DimXodim[XodimID] 1—* FactSotuv[XodimID] | faol |
| DimMijoz[MijozID] 1—* FactSotuv[MijozID] | faol |
| DimDoken[DokenID] 1—* DimXodim[DokenID] | **faol emas** (pastga qarang) |

**Nega oxirgisi faol emas:** DimDoken FactSotuv'ni ikki yo'l bilan filtrlay olardi — to'g'ridan-to'g'ri va
DimXodim orqali. Power BI ikki tablitsa o'rtasida faqat bitta faol yo'lga ruxsat beradi.
Bog'lanish modelda bor; xodimning do'koni `DimXodim[Do'kon]` ustunida (LOOKUPVALUE).

## KPI va DAX o'lchovlari

Hammasi `_Measures` jadvalida, papkalarga ajratilgan.

| Papka | O'lchovlar |
|---|---|
| 1. Asosiy KPI | Umumiy Savdo, Cheklar Soni, O'rtacha Chek, Chekdagi Tovar Soni, Sotilgan Miqdor, Tannarx Summasi, Yalpi Foyda, Foyda Marjasi %, Loyalty Ulushi %, Umumiy Savdo (mln), Umumiy Savdo (mlrd), Yalpi Foyda (mlrd) |
| 2. YoY | 5 ta KPI uchun `YoY %`, `YoY Matn` (▲/▼ strelka), `YoY Rang`; 4 ta o'lchov uchun `LY` (SAMEPERIODLASTYEAR) |
| 3. Xodimlar | Jami Xodimlar, O'rtacha Staj, Oylik O'sishi %, O'rtacha Birinchi/Joriy Oylik, Xizmat Ko'rsatilgan Cheklar |
| 4. Parametr | Tanlangan O'lchov, Tanlangan O'lchov LY, Tanlangan O'lchov (karta) |
| 6. Chuqur tahlil | Ko'prik, formatga nisbatan punkt, chegara (1σ), Pareto, chegirma, RFM, yangi/qaytgan mijozlar, staj korrelyatsiyasi (35 ta) |
| 5. What-if | Narx O'sishi Qiymati, Simulyatsiya: Yalpi Foyda, Simulyatsiya: Foyda Marjasi %, Simulyatsiya: Yalpi Foyda (mlrd) |

- **O'rtacha Chek** = tushum / noyob cheklar. **Chekdagi Tovar Soni** = chek qatorlari / cheklar.
- **YoY**: tanlangan davrning oxirgi yili o'tgan yilning shu davri bilan solishtiriladi
  (yil tanlanmasa 2025 vs 2024; 2024 + Q2 tanlansa Q2 2024 vs Q2 2023).
- **Kartalardagi pul summalari** "14,18 mlrd so'm" ko'rinishida: buning uchun `(mlrd)` o'lchovlari
  (asosiy o'lchov / 1 000 000 000, format `#,0.00 mlrd so'm`). Power BI format satrida mlrd'ga
  bo'lishni qo'llamaydi, Display units esa "bn" qo'shimchasini beradi.
- **Loyalty Ulushi %** TZ'ning KPI jadvalida bor, lekin sahifalar bo'limida unga vizual belgilanmagan:
  o'lchov modelda tayyor (54,4%), sahifaga qo'yilmagan.
- **Staj (Yil)** data oxiri — 2025-12-31 holatiga hisoblanadi (TODAY emas: data 2025 bilan tugaydi).

## Parametr va bookmark qanday ishlaydi

- **O'lchov selektori (Field Parameter)** — Overview va Products sahifalarining yuqorisida
  (sinxron). Tushum / Miqdor / Cheklar / Foyda tanlanadi: oylik line chart (joriy va o'tgan yil),
  "Tanlangan o'lchov" kartasi va Top-15 SKU shunga moslashadi.
- **Bookmark tugmalari** (Overview, yuqori o'ng): "Tushum ko'rinishi" va "Miqdor ko'rinishi"
  Top-5 do'kon va kategoriya donutini tushum ⇄ miqdor bo'yicha almashtiradi (Selection orqali
  yashirin/ko'rinadigan vizuallar). "Filtrlarni tozalash" — Reset bookmark: Yil, Chorak, Shahar
  slicerlarini tozalaydi va selektorni Tushum'ga qaytaradi.
  Desktop'da tugmani bosish uchun **Ctrl + bosish** kerak (Power BI Service'da oddiy bosish).
- **Navigatsiya tugmalari** (har sahifa, yuqori o'ng): Overview / Products / Employees.
- **What-if** (Products): "Narx o'sishi" 0–20% tanlanadi; miqdor o'zgarmaydi deb foyda va marja qayta hisoblanadi.

## Data sifati

Tekshirildi: bo'sh qiymat yo'q, takror qator yo'q, barcha ID'lar o'lchov jadvallarida bor,
`JamiSumma = Miqdor × BirlikNarx − Chegirma` hamma qatorda to'g'ri.

| Topilgan holat | Yechim |
|---|---|
| ~20% sotuv xodim ishga kirgan sanadan oldin yozilgan | `Xizmat Ko'rsatilgan Cheklar` faqat `Sana >= IshgaKirganSana` sotuvlarini hisoblaydi (`FactSotuv[Xodim Ishda]`). Umumiy tushum o'zgarmaydi. Employees sahifasida izoh bor |
| 4 ta kassirning ismi takrorlanadi | Top kassirlar grafigida `Ism (#ID)` ko'rinishi |
| 13 ta tovarning brendi "-" (go'sht, meva-sabzavot, shakar, tuz) | Brend reytingidan chiqarilgan (faqat shu vizualda) |

## TZ 8-bo'lim bilan solishtirish

| TZ kutgan | Dashboard |
|---|---|
| Go'sht ~2.95 mlrd, Sut ~1.76 mlrd, Non ~1.69 mlrd | 2.95 / 1.76 / 1.69 mlrd |
| O'rtacha chek ~322 000 so'm | 322 357 so'm |
| Chekda ~7.5 tovar | 7.49 |
| Gipermarketlar (Buyuk Ipak Yo'li, Qo'yliq) yetakchi | Qo'yliq 1.85 mlrd, Buyuk Ipak Yo'li 1.84 mlrd — 1 va 2-o'rin |

## Chuqur tahlil (TZ dan tashqari, kelishilgan qo'shimcha: 4–6 sahifalar)

TZ sahifalari (1–3) o'zgarmagan; ularga faqat 3 ta yangi navigatsiya tugmasi qo'shilgan.
Har vizual ostida haqiqiy raqamlar bilan xulosa va yechim yozilgan (2025 vs 2024).

| Sahifa | Tahlil | Asosiy xulosa |
|---|---|---|
| 4. Savdo drayverlari | Tushum ko'prigi (cheklar × o'rtacha chek) | O'sishning 96% i cheklar sonidan; o'rtacha chek deyarli o'smagan |
| | Do'kon o'sishi o'z formatiga nisbatan (punkt, chegara ±1σ = ±5,3 p.) | Mirobod +8,9 p.; Andijon −10,9 p. (mijoz oqimi to'xtagan), Beruniy −10,5 p. |
| | Hafta kunlari | Dam olish kunlari +26% chek, o'rtacha chek bir xil |
| 5. Assortiment va narx | Rentabellik kvadranti | Go'sht: ko'p tushum, past marja (18,5%); Meva-sabzavot eng foydali (33,7%) |
| | ABC + Pareto | 80% tushumni 31 SKU beradi; C guruh marjasi eng yuqori (38,7%) |
| | Chegirma samaradorligi | Chegirma miqdorni oshirmaydi, marjani 24,7% → 6,0% ga tushiradi; 164 mln so'm |
| 6. Mijozlar va xodimlar | Loyalty effekti (ANOVA p = 0,41) | Kartali va kartasiz mijozlar xaridi bir xil |
| | RFM (faqat kartali) | "Xavf ostida" 529 mijoz, kartali tushumning 15,5% i |
| | Yangi va qaytgan mijozlar | Yangi mijozlar choragiga 1 469 → 15; o'sish qaytgan mijozlardan |
| | Staj va oylik o'sishi (r = 0,87) | Kassa administratorlari yiliga +5,9 p., kassirlardan (+7,1 p.) past |

- **Punkt** = do'kon o'sishi % − formatining (Giper/Super/Mini) o'sishi %. Format o'sishi formatdagi
  do'konlar jami tushumidan hisoblanadi. **Chegara** = do'konlar farqlarining standart og'ishi (1σ);
  undan kichik farq tasodifiy tebranish deb olinadi.
- **RFM**: R va F 1–5 kvintil ballari; Kartasiz mijozlar chiqarilgan (kelishuv bo'yicha).
- **Kiritilmagan**: "g'ayrioddiy kunlar (±3σ)" — og'ishlar bayram yoki sababga bog'lanmadi (tasodifiy),
  kuchli xulosa bermaydi. Sof foyda — datada ijara, kommunal va soliq xarajatlari yo'q.
