"""KORZINKA semantic model generator (TMDL).

Writes the semantic model of Korzinka_Dashboard.pbip strictly by KORZINKA_TZ:
6 tables, 6 relationships, measures, field parameter, what-if parameter.
Run with Power BI Desktop closed.
"""
import os
import uuid

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SM = os.path.join(ROOT, "powerbi", "Korzinka_Dashboard.SemanticModel")
DEF = os.path.join(SM, "definition")
DATA_FILE = os.path.join(ROOT, "data", "KORZINKA_Data1.xlsx")

MT = "_Measures"            # measures table
FP = "O'lchov Selektori"    # field parameter table (TZ: "O'lchov selektori")
WI = "Narx O'sishi"         # what-if parameter table (TZ: optional)

MLRD = "#,0"  # so'm; Power BI does not scale with trailing commas -> cards use Display units
SOM = "#,0 \\s\\o\\‘\\m"
MLRD_TXT = "#,0.00 \\m\\l\\r\\d \\s\\o\\‘\\m"  # kartalar: 14,18 mlrd so'm
INT = "#,0"
PCT = "0.0%"


def tag():
    return str(uuid.uuid4())


def q(name):
    """Quote a TMDL object name when needed."""
    if all(c.isalnum() or c == "_" for c in name):
        return name
    return "'" + name.replace("'", "''") + "'"


def dq(name):
    """Quote a table name for DAX."""
    return "'" + name.replace("'", "''") + "'"


def ind(text, n):
    pad = "\t" * n
    return "\n".join(pad + line if line.strip() else "" for line in text.strip("\n").split("\n"))


# ---------------------------------------------------------------- columns
# (name, tmdl dataType, M type, formatString, summarizeBy, hidden, extra lines)
def col(name, dtype, fmt=None, summ="none", hidden=False, extra=()):
    return dict(name=name, dtype=dtype, fmt=fmt, summ=summ, hidden=hidden, extra=list(extra))


MTYPE = {"int64": "Int64.Type", "string": "type text", "dateTime": "type date", "double": "type number"}

TABLES = {
    "DimSana": [
        col("Sana", "dateTime", "yyyy-mm-dd", extra=["isKey"]),
        col("Yil", "int64", "0"),
        col("Chorak", "string"),
        col("Oy", "int64", "0", hidden=True),
        col("OyNomi", "string", extra=["sortByColumn: Oy"]),
        col("YilOy", "string"),
        col("HaftaKuni", "int64", "0", hidden=True),
        col("HaftaKuniNomi", "string", extra=["sortByColumn: HaftaKuni"]),
        col("DamOlishKuni", "string"),
    ],
    "DimDoken": [
        col("DokenID", "int64", "0", hidden=True),
        col("DokenNomi", "string"),
        col("Shahar", "string"),
        col("Tuman", "string"),
        col("Format", "string"),
        col("OchilganSana", "dateTime", "yyyy-mm-dd"),
    ],
    "DimMahsulot": [
        col("MahsulotID", "int64", "0", hidden=True),
        col("MahsulotNomi", "string"),
        col("Kategoriya", "string"),
        col("Brend", "string"),
        col("Birlik", "string"),
        col("Narx", "int64", INT),
        col("Tannarx", "int64", INT),
    ],
    "DimXodim": [
        col("XodimID", "int64", "0", hidden=True),
        col("IsmFamiliya", "string"),
        col("DokenID", "int64", "0", hidden=True),
        col("Lavozim", "string"),
        col("IshgaKirganSana", "dateTime", "yyyy-mm-dd"),
        col("BirinchiOylik", "int64", INT),
        col("JoriyOylik", "int64", INT),
    ],
    "DimMijoz": [
        col("MijozID", "int64", "0", hidden=True),
        col("MijozTuri", "string"),
        col("Shahar", "string"),
    ],
    "FactSotuv": [
        col("SotuvID", "int64", "0", hidden=True),
        col("ChekID", "int64", "0", hidden=True),
        col("Sana", "dateTime", "yyyy-mm-dd", hidden=True),
        col("DokenID", "int64", "0", hidden=True),
        col("MahsulotID", "int64", "0", hidden=True),
        col("XodimID", "int64", "0", hidden=True),
        col("MijozID", "int64", "0", hidden=True),
        col("Miqdor", "int64", INT, summ="sum"),
        col("BirlikNarx", "int64", INT, summ="none"),
        col("Chegirma", "int64", INT, summ="sum"),
        col("JamiSumma", "int64", INT, summ="sum"),
    ],
}

# calculated columns: table -> list of (name, dax, dataType, format, hidden, extra)
CALC_COLUMNS = {
    "DimXodim": [
        ("Staj (Yil)",
         "VAR _oxirgiSana = MAX ( DimSana[Sana] )  -- data oxiri: 2025-12-31\n"
         "RETURN YEARFRAC ( DimXodim[IshgaKirganSana], _oxirgiSana )",
         "double", "0.0", False, []),
        ("Staj Guruhi Tartib",
         "VAR _s = DimXodim[Staj (Yil)]\n"
         "RETURN SWITCH ( TRUE (), _s < 1, 1, _s < 2, 2, _s < 3, 3, 4 )",
         "int64", "0", True, []),
        ("Staj Guruhi",
         "SWITCH ( DimXodim[Staj Guruhi Tartib], 1, \"0-1 yil\", 2, \"1-2 yil\", 3, \"2-3 yil\", \"3+ yil\" )",
         "string", None, False, ["sortByColumn: 'Staj Guruhi Tartib'"]),
        ("Do'kon",
         "LOOKUPVALUE ( DimDoken[DokenNomi], DimDoken[DokenID], DimXodim[DokenID] )",
         "string", None, False, []),
        ("Xodim",
         "DimXodim[IsmFamiliya] & \" (#\" & DimXodim[XodimID] & \")\"",
         "string", None, False, []),
    ],
    "DimSana": [
        ("Chorak Tartib", "DimSana[Yil] * 10 + VALUE ( RIGHT ( DimSana[Chorak], 1 ) )", "int64", "0", True, []),
        ("YilChorak", "DimSana[Yil] & \" \" & DimSana[Chorak]", "string", None, False,
         ["sortByColumn: 'Chorak Tartib'"]),
    ],
    "DimMahsulot": [
        ("ABC Sinf",
         "-- Pareto: tovarlar tushum bo'yicha kamayish tartibida; jamg'arma ulush <=80% A, <=95% B, qolgani C\n"
         "VAR _s = CALCULATE ( SUM ( FactSotuv[JamiSumma] ) )\n"
         "VAR _jami = CALCULATE ( SUM ( FactSotuv[JamiSumma] ), ALL ( DimMahsulot ) )\n"
         "VAR _oldingi =\n"
         "    SUMX (\n"
         "        FILTER ( ALL ( DimMahsulot ), CALCULATE ( SUM ( FactSotuv[JamiSumma] ) ) > _s ),\n"
         "        CALCULATE ( SUM ( FactSotuv[JamiSumma] ) )\n"
         "    )\n"
         "VAR _ulush = DIVIDE ( _oldingi + _s, _jami )\n"
         "RETURN SWITCH ( TRUE (), _ulush <= 0.8, \"A\", _ulush <= 0.95, \"B\", \"C\" )",
         "string", None, False, []),
    ],
    "DimMijoz": [
        ("Birinchi Xarid", "CALCULATE ( MIN ( FactSotuv[Sana] ) )", "dateTime", "yyyy-mm-dd", False, []),
        ("RFM Oxirgi Xarid (kun)",
         "-- Recency: oxirgi xariddan data oxirigacha (2025-12-31) o'tgan kunlar\n"
         "VAR _oxirgi = CALCULATE ( MAX ( FactSotuv[Sana] ) )\n"
         "RETURN IF ( NOT ISBLANK ( _oxirgi ), DATEDIFF ( _oxirgi, MAX ( DimSana[Sana] ), DAY ) )",
         "int64", "0", False, []),
        ("RFM Tashriflar", "CALCULATE ( DISTINCTCOUNT ( FactSotuv[ChekID] ) )", "int64", "0", False, []),
        ("RFM R Ball",
         "-- 1..5 kvintil; faqat kartali mijozlar (Kartasiz chiqarilgan)\n"
         "VAR _r = DimMijoz[RFM Oxirgi Xarid (kun)]\n"
         "VAR _baza = FILTER ( ALL ( DimMijoz ), DimMijoz[MijozTuri] <> \"Kartasiz\" && NOT ISBLANK ( DimMijoz[RFM Tashriflar] ) )\n"
         "VAR _n = COUNTROWS ( _baza )\n"
         "VAR _rank = COUNTROWS ( FILTER ( _baza, DimMijoz[RFM Oxirgi Xarid (kun)] > _r ) ) + 1\n"
         "RETURN IF ( DimMijoz[MijozTuri] <> \"Kartasiz\" && NOT ISBLANK ( _r ), ROUNDUP ( _rank / _n * 5, 0 ) )",
         "int64", "0", True, []),
        ("RFM F Ball",
         "VAR _f = DimMijoz[RFM Tashriflar]\n"
         "VAR _baza = FILTER ( ALL ( DimMijoz ), DimMijoz[MijozTuri] <> \"Kartasiz\" && NOT ISBLANK ( DimMijoz[RFM Tashriflar] ) )\n"
         "VAR _n = COUNTROWS ( _baza )\n"
         "VAR _rank = COUNTROWS ( FILTER ( _baza, DimMijoz[RFM Tashriflar] < _f ) ) + 1\n"
         "RETURN IF ( DimMijoz[MijozTuri] <> \"Kartasiz\" && NOT ISBLANK ( _f ), ROUNDUP ( _rank / _n * 5, 0 ) )",
         "int64", "0", True, []),
        ("RFM Segment Tartib",
         "VAR _r = DimMijoz[RFM R Ball]\n"
         "VAR _f = DimMijoz[RFM F Ball]\n"
         "RETURN\n"
         "    SWITCH (\n"
         "        TRUE (),\n"
         "        ISBLANK ( _r ), BLANK (),\n"
         "        _r >= 4 && _f >= 4, 1,\n"
         "        _r >= 3 && _f >= 3, 2,\n"
         "        _r >= 3, 3,\n"
         "        _f >= 3, 4,\n"
         "        5\n"
         "    )",
         "int64", "0", True, []),
        ("RFM Segment",
         "SWITCH (\n"
         "    DimMijoz[RFM Segment Tartib],\n"
         "    1, \"Chempionlar\",\n"
         "    2, \"Sodiq\",\n"
         "    3, \"Istiqbolli\",\n"
         "    4, \"Xavf ostida\",\n"
         "    5, \"Yo'qotilgan\"\n"
         ")",
         "string", None, False, ["sortByColumn: 'RFM Segment Tartib'"]),
    ],
    "FactSotuv": [
        ("Chegirma Darajasi Tartib",
         "ROUND ( DIVIDE ( FactSotuv[Chegirma], FactSotuv[Miqdor] * FactSotuv[BirlikNarx] ), 2 ) * 100",
         "int64", "0", True, []),
        ("Chegirma Darajasi", "FORMAT ( FactSotuv[Chegirma Darajasi Tartib], \"0\" ) & \"%\"", "string", None, False,
         ["sortByColumn: 'Chegirma Darajasi Tartib'"]),
        ("Xodim Ishda",
         "-- 1 = sotuv xodim ishga kirgandan keyin yozilgan (kelishilgan 1-yo'l)\n"
         "IF ( FactSotuv[Sana] >= RELATED ( DimXodim[IshgaKirganSana] ), 1, 0 )",
         "int64", "0", True, []),
    ],
}

# ---------------------------------------------------------------- measures
M = []  # (name, dax, format, folder, description, formatStringDefinition)


def meas(name, dax, fmt, folder, desc="", fsd=None):
    M.append((name, dax, fmt, folder, desc, fsd))


F1, F2, F3, F4, F5 = "1. Asosiy KPI", "2. YoY", "3. Xodimlar", "4. Parametr", "5. What-if"

meas("Umumiy Savdo", "SUM ( FactSotuv[JamiSumma] )", MLRD, F1, "Jami tushum (so'm), chegirmadan keyin")
meas("Cheklar Soni", "DISTINCTCOUNT ( FactSotuv[ChekID] )", INT, F1, "Noyob cheklar soni")
meas("O'rtacha Chek", "DIVIDE ( [Umumiy Savdo], [Cheklar Soni] )", SOM, F1, "Bitta chekdagi o'rtacha summa")
meas("Chekdagi Tovar Soni", "DIVIDE ( COUNTROWS ( FactSotuv ), [Cheklar Soni] )", "0.00", F1,
     "Bitta chekdagi o'rtacha tovar (qator) soni")
meas("Sotilgan Miqdor", "SUM ( FactSotuv[Miqdor] )", INT, F1, "Sotilgan tovar (dona)")
meas("Tannarx Summasi", "SUMX ( FactSotuv, FactSotuv[Miqdor] * RELATED ( DimMahsulot[Tannarx] ) )", MLRD, F1,
     "Sotilgan tovarlar tannarxi")
meas("Yalpi Foyda", "[Umumiy Savdo] - [Tannarx Summasi]", MLRD, F1, "Tushum - tannarx")
meas("Umumiy Savdo (mln)", "DIVIDE ( [Umumiy Savdo], 1000000 )", "#,0.0", F1,
     "Tushum, mln so'm (Do'kon x Kategoriya matritsasi uchun)")
meas("Umumiy Savdo (mlrd)", "DIVIDE ( [Umumiy Savdo], 1000000000 )", MLRD_TXT, F1, "Karta uchun: tushum mlrd so'mda")
meas("Yalpi Foyda (mlrd)", "DIVIDE ( [Yalpi Foyda], 1000000000 )", MLRD_TXT, F1, "Karta uchun: yalpi foyda mlrd so'mda")
meas("Foyda Marjasi %", "DIVIDE ( [Yalpi Foyda], [Umumiy Savdo] )", PCT, F1, "Yalpi foyda / tushum")
meas("Loyalty Ulushi %",
     "DIVIDE (\n    CALCULATE ( [Umumiy Savdo], KEEPFILTERS ( DimMijoz[MijozTuri] IN { \"Klubkart\", \"Premium\" } ) ),\n    [Umumiy Savdo]\n)",
     PCT, F1, "Klubkart/Premium mijozlar tushumi ulushi")

# YoY for the 5 Overview KPI cards
for base, fmt in [("Umumiy Savdo", MLRD), ("Cheklar Soni", INT), ("O'rtacha Chek", SOM),
                  ("Chekdagi Tovar Soni", "0.00"), ("Foyda Marjasi %", PCT)]:
    meas(f"{base} YoY %",
         "VAR _yil = MAX ( DimSana[Yil] )\n"
         f"VAR _joriy = CALCULATE ( [{base}], DimSana[Yil] = _yil )\n"
         f"VAR _otgan = CALCULATE ( [{base}], DimSana[Yil] = _yil - 1 )\n"
         "RETURN\n    IF ( NOT ISBLANK ( _joriy ) && NOT ISBLANK ( _otgan ), DIVIDE ( _joriy - _otgan, _otgan ) )",
         PCT, F2, "Tanlangan davrning oxirgi yili, o'tgan yilning shu davriga nisbatan")
    meas(f"{base} YoY Matn",
         f"VAR _p = [{base} YoY %]\n"
         "VAR _yil = MAX ( DimSana[Yil] )\n"
         "RETURN\n"
         "    IF (\n"
         "        ISBLANK ( _p ),\n"
         "        \"YoY: taqqoslash uchun o'tgan yil yo'q\",\n"
         "        IF ( _p >= 0, \"▲ \", \"▼ \" ) & FORMAT ( ABS ( _p ), \"0.0%\" )\n"
         "            & \"  YoY (\" & _yil & \" vs \" & ( _yil - 1 ) & \")\"\n"
         "    )",
         None, F2, "Karta uchun YoY strelka va matn")
    meas(f"{base} YoY Rang",
         f"VAR _p = [{base} YoY %]\n"
         "RETURN IF ( ISBLANK ( _p ), \"#8A8A8A\", IF ( _p >= 0, \"#1E8E3E\", \"#D93025\" ) )",
         None, F2, "YoY matni rangi")

# LY (SAMEPERIODLASTYEAR) for the 4 parameter measures
for base, fmt in [("Umumiy Savdo", MLRD), ("Sotilgan Miqdor", INT), ("Cheklar Soni", INT), ("Yalpi Foyda", MLRD)]:
    meas(f"{base} LY", f"CALCULATE ( [{base}], SAMEPERIODLASTYEAR ( DimSana[Sana] ) )", fmt, F2,
         "O'tgan yilning shu davri (SAMEPERIODLASTYEAR)")

# Employees
meas("Jami Xodimlar", "COUNTROWS ( DimXodim )", INT, F3, "Xodimlar soni")
meas("O'rtacha Staj", "AVERAGE ( DimXodim[Staj (Yil)] )", r"0.0 \y\i\l", F3, "O'rtacha staj, yil (2025-12-31 holatiga)")
meas("Oylik O'sishi %",
     "AVERAGEX (\n    DimXodim,\n    DIVIDE ( DimXodim[JoriyOylik] - DimXodim[BirinchiOylik], DimXodim[BirinchiOylik] )\n)",
     PCT, F3, "Birinchi oylikdan joriy oylikkacha o'sish (o'rtacha)")
meas("O'rtacha Birinchi Oylik", "AVERAGE ( DimXodim[BirinchiOylik] )", SOM, F3, "")
meas("O'rtacha Joriy Oylik", "AVERAGE ( DimXodim[JoriyOylik] )", SOM, F3, "")
meas("Xizmat Ko'rsatilgan Cheklar",
     "-- Xodim ishga kirgunicha yozilgan sotuvlar hisobga olinmaydi (kelishilgan 1-yo'l)\n"
     "CALCULATE ( DISTINCTCOUNT ( FactSotuv[ChekID] ), FactSotuv[Xodim Ishda] = 1 )",
     INT, F3, "Xodim ishga kirgandan keyin xizmat ko'rsatgan cheklar")

# Field parameter helpers
SEL = f"SELECTEDVALUE ( {dq(FP)}[{FP} Tartib], 0 )"
meas("Tanlangan O'lchov",
     f"SWITCH (\n    {SEL},\n    0, [Umumiy Savdo],\n    1, [Sotilgan Miqdor],\n    2, [Cheklar Soni],\n    3, [Yalpi Foyda]\n)",
     None, F4, "O'lchov selektorida tanlangan ko'rsatkich (Top-N saralash uchun)",
     fsd=f'SWITCH ( {SEL}, 0, "{MLRD}", 3, "{MLRD}", "{INT}" )')
meas("Tanlangan O'lchov LY",
     f"SWITCH (\n    {SEL},\n    0, [Umumiy Savdo LY],\n    1, [Sotilgan Miqdor LY],\n    2, [Cheklar Soni LY],\n    3, [Yalpi Foyda LY]\n)",
     None, F4, "Tanlangan ko'rsatkichning o'tgan yildagi qiymati (SAMEPERIODLASTYEAR)",
     fsd=f'SWITCH ( {SEL}, 0, "{MLRD}", 3, "{MLRD}", "{INT}" )')

meas("Tanlangan O'lchov (karta)",
     f"SWITCH (\n    {SEL},\n    0, DIVIDE ( [Umumiy Savdo], 1000000000 ),\n    1, [Sotilgan Miqdor],\n    2, [Cheklar Soni],\n    3, DIVIDE ( [Yalpi Foyda], 1000000000 )\n)",
     None, F4, "Selektor kartasi uchun: pul ko'rsatkichlari mlrd so'mda",
     fsd=f'SWITCH ( {SEL}, 0, "{MLRD_TXT}", 3, "{MLRD_TXT}", "{INT}" )')

# What-if (TZ: ixtiyoriy)
meas("Simulyatsiya: Yalpi Foyda",
     f"[Yalpi Foyda] + [Umumiy Savdo] * [{WI} Qiymati]", MLRD, F5,
     "Narx X% oshsa (miqdor o'zgarmaydi deb) yalpi foyda")
meas("Simulyatsiya: Foyda Marjasi %",
     f"DIVIDE ( [Simulyatsiya: Yalpi Foyda], [Umumiy Savdo] * ( 1 + [{WI} Qiymati] ) )", PCT, F5,
     "Narx X% oshsa foyda marjasi")
meas("Simulyatsiya: Yalpi Foyda (mlrd)", "DIVIDE ( [Simulyatsiya: Yalpi Foyda], 1000000000 )", MLRD_TXT, F5,
     "Karta uchun: simulyatsiya foydasi mlrd so'mda")


# ---------------------------------------------------------------- Chuqur tahlil (TZ dan tashqari, kelishilgan)
F6 = "6. Chuqur tahlil"
KB = "Ko'prik Bosqich"
PP = "+0.0;-0.0;0.0"
# 4-sahifa: savdo drayverlari
meas("Ko'prik Qiymati (mln)",
     "-- O'tgan yil tushumi -> cheklar soni effekti -> o'rtacha chek effekti; jami = joriy yil tushumi\n"
     "VAR _y = MAX ( DimSana[Yil] )\n"
     "VAR _s1 = CALCULATE ( [Umumiy Savdo], DimSana[Yil] = _y - 1 )\n"
     "VAR _c1 = CALCULATE ( [Cheklar Soni], DimSana[Yil] = _y - 1 )\n"
     "VAR _s2 = CALCULATE ( [Umumiy Savdo], DimSana[Yil] = _y )\n"
     "VAR _c2 = CALCULATE ( [Cheklar Soni], DimSana[Yil] = _y )\n"
     "VAR _a1 = DIVIDE ( _s1, _c1 )\n"
     "VAR _a2 = DIVIDE ( _s2, _c2 )\n"
     f"VAR _v =\n    SWITCH (\n        SELECTEDVALUE ( {dq(KB)}[Tartib] ),\n"
     "        1, _s1,\n        2, ( _c2 - _c1 ) * _a1,\n        3, ( _a2 - _a1 ) * _c2,\n        _s2\n    )\n"
     "RETURN DIVIDE ( _v, 1000000 )",
     "#,0", F6, "Tushum ko'prigi, mln so'm: tushum = cheklar soni x o'rtacha chek")
meas("Format O'sishi %",
     "-- Do'kon formatining (Giper/Super/Mini) umumiy tushum o'sishi\n"
     "VAR _f = SELECTEDVALUE ( DimDoken[Format] )\n"
     "RETURN CALCULATE ( [Umumiy Savdo YoY %], REMOVEFILTERS ( DimDoken ), DimDoken[Format] = _f )",
     PCT, F6, "Do'kon formatining YoY o'sishi (mo'ljal)")
meas("Formatga Nisbatan (p.)",
     "-- punkt = do'kon o'sishi % - formatining o'sishi %\n"
     "IF (\n    HASONEVALUE ( DimDoken[DokenID] ),\n"
     "    ( [Umumiy Savdo YoY %] - [Format O'sishi %] ) * 100\n)",
     PP, F6, "Do'kon o'sishining o'z formati o'sishidan farqi, punkt")
meas("Chegara (p.)",
     "-- +-1 standart og'ish: do'konlar farqlarining tarqoqligi\n"
     "STDEVX.P ( ALL ( DimDoken ), [Formatga Nisbatan (p.)] )",
     "0.0", F6, "Ajratib ko'rsatish chegarasi, punkt (1 sigma)")
meas("Holat",
     "VAR _d = [Formatga Nisbatan (p.)]\nVAR _c = [Chegara (p.)]\n"
     "RETURN\n    SWITCH (\n        TRUE (),\n        ISBLANK ( _d ), BLANK (),\n"
     "        _d > _c, \"Formatidan oldinda\",\n        _d < -_c, \"Formatidan orqada\",\n        \"Formatiga teng\"\n    )",
     None, F6, "Do'kon holati: +-chegara bo'yicha")
meas("Holat Rangi",
     "VAR _d = [Formatga Nisbatan (p.)]\nVAR _c = [Chegara (p.)]\n"
     "RETURN SWITCH ( TRUE (), _d > _c, \"#1F6FB2\", _d < -_c, \"#D9480F\", \"#4B5563\" )",
     None, F6, "Holat rangi")
meas("Do'konlar: Oldinda", "COUNTROWS ( FILTER ( ALL ( DimDoken ), [Holat] = \"Formatidan oldinda\" ) )", INT, F6,
     "Formatidan chegaradan ko'p oldindagi do'konlar")
meas("Do'konlar: Teng", "COUNTROWS ( FILTER ( ALL ( DimDoken ), [Holat] = \"Formatiga teng\" ) )", INT, F6, "")
meas("Do'konlar: Orqada", "COUNTROWS ( FILTER ( ALL ( DimDoken ), [Holat] = \"Formatidan orqada\" ) )", INT, F6,
     "Formatidan chegaradan ko'p orqadagi do'konlar")
meas("Hafta Kuni Rangi",
     "IF ( SELECTEDVALUE ( DimSana[DamOlishKuni] ) = \"Ha\", \"#C8102E\", \"#1F6FB2\" )", None, F6,
     "Dam olish kunlari ajratib ko'rsatiladi")
meas("Kunlik O'rtacha Cheklar", "DIVIDE ( [Cheklar Soni], COUNTROWS ( DimSana ) )", "0.0", F6,
     "Bir kunga to'g'ri keladigan o'rtacha cheklar")
# 5-sahifa: assortiment va narx
meas("O'rtacha Kategoriya Tushumi (mln)",
     "AVERAGEX ( ALL ( DimMahsulot[Kategoriya] ), [Umumiy Savdo (mln)] )", "#,0", F6,
     "Kvadrant chizig'i: kategoriyalar tushumining o'rtachasi")
meas("Tarmoq Marjasi %", "CALCULATE ( [Foyda Marjasi %], ALL ( DimMahsulot ) )", PCT, F6,
     "Kvadrant chizig'i: butun tarmoq marjasi")
meas("Jamg'arma Ulush %",
     "VAR _s = [Umumiy Savdo]\n"
     "VAR _jami = CALCULATE ( [Umumiy Savdo], ALL ( DimMahsulot ) )\n"
     "RETURN\n    IF (\n        NOT ISBLANK ( _s ),\n        DIVIDE (\n"
     "            CALCULATE (\n                SUMX ( FILTER ( ALL ( DimMahsulot[MahsulotNomi] ), [Umumiy Savdo] >= _s ), [Umumiy Savdo] ),\n"
     "                REMOVEFILTERS ( DimMahsulot )\n            ),\n            _jami\n        )\n    )",
     PCT, F6, "Pareto: tovar va undan ko'p sotilganlarning jamg'arma ulushi")
meas("ABC Rang",
     "SWITCH ( SELECTEDVALUE ( DimMahsulot[ABC Sinf] ), \"A\", \"#1F6FB2\", \"B\", \"#8DB6DD\", \"#C7CDD4\" )",
     None, F6, "Pareto ustunlari rangi")
meas("SKU Soni", "COUNTROWS ( DimMahsulot )", INT, F6, "Tovarlar soni")
meas("Tushum Ulushi %", "DIVIDE ( [Umumiy Savdo], CALCULATE ( [Umumiy Savdo], ALL ( DimMahsulot ) ) )", PCT, F6,
     "Tushumdagi ulush")
meas("Qatordagi O'rtacha Miqdor", "AVERAGE ( FactSotuv[Miqdor] )", "0.00", F6, "Bitta chek qatoridagi o'rtacha miqdor")
meas("Chegirma Summasi (mln)", "DIVIDE ( SUM ( FactSotuv[Chegirma] ), 1000000 )",
     "#,0.0 \\m\\l\\n \\s\\o\\‘\\m", F6, "Berilgan chegirmalar, mln so'm")
# 6-sahifa: mijozlar va xodimlar
meas("Tashrif Chastotasi", "DIVIDE ( [Cheklar Soni], DISTINCTCOUNT ( FactSotuv[MijozID] ) )", "0.00", F6,
     "Bitta mijozga to'g'ri keladigan cheklar")
meas("Faol Kartali Mijozlar",
     "CALCULATE ( DISTINCTCOUNT ( FactSotuv[MijozID] ), DimMijoz[MijozTuri] <> \"Kartasiz\" )", INT, F6,
     "Davrda xarid qilgan kartali mijozlar")
meas("Yangi Kartali Mijozlar",
     "VAR _a = MIN ( DimSana[Sana] )\nVAR _b = MAX ( DimSana[Sana] )\n"
     "RETURN\n    COUNTROWS (\n        FILTER (\n            DimMijoz,\n"
     "            DimMijoz[MijozTuri] <> \"Kartasiz\"\n                && DimMijoz[Birinchi Xarid] >= _a\n"
     "                && DimMijoz[Birinchi Xarid] <= _b\n        )\n    ) + 0",
     INT, F6, "Birinchi xaridi shu davrda bo'lgan kartali mijozlar")
meas("Qaytgan Kartali Mijozlar", "[Faol Kartali Mijozlar] - [Yangi Kartali Mijozlar]", INT, F6,
     "Ilgari ham xarid qilgan faol kartali mijozlar")
meas("RFM Mijozlar", "COUNTROWS ( DimMijoz )", INT, F6, "Mijozlar soni")
meas("RFM Tushum Ulushi %",
     "DIVIDE (\n    [Umumiy Savdo],\n"
     "    CALCULATE ( [Umumiy Savdo], REMOVEFILTERS ( DimMijoz ), DimMijoz[MijozTuri] <> \"Kartasiz\" )\n)",
     PCT, F6, "Kartali mijozlar tushumidagi ulush")
meas("O'rtacha Oxirgi Xarid (kun)", "AVERAGE ( DimMijoz[RFM Oxirgi Xarid (kun)] )", "0", F6, "")
meas("O'rtacha Tashriflar", "AVERAGE ( DimMijoz[RFM Tashriflar] )", "0.0", F6, "3 yildagi cheklar soni")
meas("Oylik O'sishi (xodim)",
     "DIVIDE ( SUM ( DimXodim[JoriyOylik] ) - SUM ( DimXodim[BirinchiOylik] ), SUM ( DimXodim[BirinchiOylik] ) )",
     PCT, F6, "Scatter uchun: xodimning oylik o'sishi")
meas("Staj (xodim)", "AVERAGE ( DimXodim[Staj (Yil)] )", "0.0", F6, "Scatter uchun: staj, yil")
_XY = ("VAR _t =\n    ADDCOLUMNS (\n        DimXodim,\n        \"@x\", DimXodim[Staj (Yil)],\n"
       "        \"@y\", DIVIDE ( DimXodim[JoriyOylik] - DimXodim[BirinchiOylik], DimXodim[BirinchiOylik] )\n    )\n"
       "VAR _mx = AVERAGEX ( _t, [@x] )\nVAR _my = AVERAGEX ( _t, [@y] )\n"
       "VAR _sxy = SUMX ( _t, ( [@x] - _mx ) * ( [@y] - _my ) )\n"
       "VAR _sxx = SUMX ( _t, ( [@x] - _mx ) ^ 2 )\nVAR _syy = SUMX ( _t, ( [@y] - _my ) ^ 2 )\n")
meas("Staj-Oylik Korrelyatsiyasi", _XY + "RETURN DIVIDE ( _sxy, SQRT ( _sxx * _syy ) )", "0.00", F6,
     "Pearson r: staj va oylik o'sishi")
meas("Yillik Oylik O'sishi (p.)", _XY + "RETURN DIVIDE ( _sxy, _sxx ) * 100", "0.0", F6,
     "Har bir yil staj uchun oylik o'sishi, punkt (regressiya qiyaligi)")


# ---------------------------------------------------------------- writers
def m_partition(table, cols):
    types = ", ".join('{"%s", %s}' % (c["name"], MTYPE[c["dtype"]]) for c in cols)
    return (
        "let\n"
        "    Manba = Excel.Workbook ( File.Contents ( FaylYoli ), null, true ),\n"
        f"    Varaq = Manba{{[Item = \"{table}\", Kind = \"Sheet\"]}}[Data],\n"
        "    Sarlavha = Table.PromoteHeaders ( Varaq, [PromoteAllScalars = true] ),\n"
        f"    Turlar = Table.TransformColumnTypes ( Sarlavha, {{{types}}} )\n"
        "in\n"
        "    Turlar"
    )


def column_block(c):
    lines = [f"\tcolumn {q(c['name'])}", f"\t\tdataType: {c['dtype']}"]
    if c["hidden"]:
        lines.append("\t\tisHidden")
    if c["fmt"]:
        lines.append(f"\t\tformatString: {c['fmt']}")
    lines.append(f"\t\tlineageTag: {tag()}")
    lines.append(f"\t\tsummarizeBy: {c['summ']}")
    lines.append(f"\t\tsourceColumn: {c['name']}")
    for e in c["extra"]:
        lines.append(f"\t\t{e}")
    lines.append("")
    lines.append("\t\tannotation SummarizationSetBy = User")
    if c["dtype"] == "dateTime":
        lines.append("")
        lines.append("\t\tannotation UnderlyingDateTimeDataType = Date")
    return "\n".join(lines)


def calc_column_block(name, dax, dtype, fmt, hidden, extra):
    lines = [f"\tcolumn {q(name)} =", ind(dax, 3), f"\t\tdataType: {dtype}"]
    if hidden:
        lines.append("\t\tisHidden")
    if fmt:
        lines.append(f"\t\tformatString: {fmt}")
    lines.append(f"\t\tlineageTag: {tag()}")
    lines.append("\t\tsummarizeBy: none")
    for e in extra:
        lines.append(f"\t\t{e}")
    lines.append("")
    lines.append("\t\tannotation SummarizationSetBy = User")
    return "\n".join(lines)


def measure_block(name, dax, fmt, folder, desc, fsd):
    out = []
    if desc:
        out.append(f"\t/// {desc}")
    out.append(f"\tmeasure {q(name)} =")
    out.append(ind(dax, 3))
    if fmt:
        out.append(f"\t\tformatString: {fmt}")
    out.append(f"\t\tdisplayFolder: {folder}")
    out.append(f"\t\tlineageTag: {tag()}")
    if fsd:
        out.append("")
        out.append(f"\t\tformatStringDefinition = {fsd}")
    return "\n".join(out)


def write(path, text):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(text.rstrip("\n") + "\n")


def build():
    tdir = os.path.join(DEF, "tables")
    if os.path.isdir(tdir):
        for fn in os.listdir(tdir):
            os.remove(os.path.join(tdir, fn))

    # data tables
    for table, cols in TABLES.items():
        parts = [f"table {q(table)}", f"\tlineageTag: {tag()}"]
        if table == "DimSana":
            parts.append("\tdataCategory: Time")
        parts.append("")
        for c in cols:
            parts.append(column_block(c))
            parts.append("")
        for cc in CALC_COLUMNS.get(table, []):
            parts.append(calc_column_block(*cc))
            parts.append("")
        parts.append(f"\tpartition {q(table)} = m")
        parts.append("\t\tmode: import")
        parts.append("\t\tsource =")
        parts.append(ind(m_partition(table, cols), 4))
        parts.append("")
        parts.append("\tannotation PBI_ResultType = Table")
        write(os.path.join(tdir, f"{table}.tmdl"), "\n".join(parts))

    # measures table
    parts = [f"table {q(MT)}", f"\tlineageTag: {tag()}", ""]
    for mm in M:
        if mm[3] == F5:
            continue
        parts.append(measure_block(*mm))
        parts.append("")
    for mm in M:
        if mm[3] == F5:
            parts.append(measure_block(*mm))
            parts.append("")
    parts += [
        "\tcolumn Ustun",
        "\t\tdataType: string",
        "\t\tisHidden",
        f"\t\tlineageTag: {tag()}",
        "\t\tsummarizeBy: none",
        "\t\tsourceColumn: Ustun",
        "",
        "\t\tannotation SummarizationSetBy = Automatic",
        "",
        f"\tpartition {q(MT)} = m",
        "\t\tmode: import",
        "\t\tsource =",
        ind('#table ( type table [Ustun = text], {} )', 4),
        "",
        "\tannotation PBI_ResultType = Table",
    ]
    write(os.path.join(tdir, f"{MT}.tmdl"), "\n".join(parts))

    # field parameter (TZ 6: Tushum / Miqdor / Buyurtma(Cheklar) / Foyda)
    fp_src = (
        "{\n"
        f"    (\"Tushum\", NAMEOF ( {dq(MT)}[Umumiy Savdo] ), 0),\n"
        f"    (\"Miqdor\", NAMEOF ( {dq(MT)}[Sotilgan Miqdor] ), 1),\n"
        f"    (\"Cheklar\", NAMEOF ( {dq(MT)}[Cheklar Soni] ), 2),\n"
        f"    (\"Foyda\", NAMEOF ( {dq(MT)}[Yalpi Foyda] ), 3)\n"
        "}"
    )
    fp = f"""table {q(FP)}
	lineageTag: {tag()}

	column {q(FP)}
		lineageTag: {tag()}
		summarizeBy: none
		sourceColumn: [Value1]
		sortByColumn: {q(FP + ' Tartib')}

		relatedColumnDetails
			groupByColumn: {q(FP + ' Maydonlar')}

		annotation SummarizationSetBy = Automatic

	column {q(FP + ' Maydonlar')}
		isHidden
		lineageTag: {tag()}
		summarizeBy: none
		sourceColumn: [Value2]
		sortByColumn: {q(FP + ' Tartib')}

		extendedProperty ParameterMetadata =
				{{
				  "version": 3,
				  "kind": 2
				}}

		annotation SummarizationSetBy = Automatic

	column {q(FP + ' Tartib')}
		isHidden
		formatString: 0
		lineageTag: {tag()}
		summarizeBy: sum
		sourceColumn: [Value3]

		annotation SummarizationSetBy = Automatic

	partition {q(FP)} = calculated
		mode: import
		source =
{ind(fp_src, 4)}

	annotation PBI_Id = {uuid.uuid4().hex}
"""
    write(os.path.join(tdir, f"{FP}.tmdl"), fp)

    # what-if parameter (TZ 6: ixtiyoriy narx o'sishi % simulyatsiyasi)
    wi = f"""table {q(WI)}
	lineageTag: {tag()}

	/// Narx o'sishi foizi (0% - 20%)
	measure {q(WI + ' Qiymati')} = SELECTEDVALUE ( {dq(WI)}[{WI}], 0 )
		formatString: 0%
		displayFolder: {F5}
		lineageTag: {tag()}

	column {q(WI)}
		formatString: 0%
		lineageTag: {tag()}
		summarizeBy: none
		sourceColumn: [Value]

		extendedProperty ParameterMetadata =
				{{
				  "version": 0
				}}

		annotation SummarizationSetBy = User

	partition {q(WI)} = calculated
		mode: import
		source = GENERATESERIES ( 0, 0.2, 0.05 )

	annotation PBI_Id = {uuid.uuid4().hex}
"""
    write(os.path.join(tdir, f"{WI}.tmdl"), wi)

    # tushum ko'prigi bosqichlari (chuqur tahlil, 4-sahifa)
    kb = f"""table {q(KB)}
	lineageTag: {tag()}

	column Bosqich
		dataType: string
		lineageTag: {tag()}
		summarizeBy: none
		sourceColumn: [Bosqich]
		sortByColumn: Tartib

		annotation SummarizationSetBy = Automatic

	column Tartib
		dataType: int64
		isHidden
		formatString: 0
		lineageTag: {tag()}
		summarizeBy: none
		sourceColumn: [Tartib]

		annotation SummarizationSetBy = Automatic

	partition {q(KB)} = calculated
		mode: import
		source = DATATABLE ( "Bosqich", STRING, "Tartib", INTEGER, {{ {{ "O'tgan yil tushumi", 1 }}, {{ "Cheklar soni effekti", 2 }}, {{ "O'rtacha chek effekti", 3 }} }} )

	annotation PBI_Id = {uuid.uuid4().hex}
"""
    write(os.path.join(tdir, f"{KB}.tmdl"), kb)

    # relationships (TZ 3)
    rels = [
        ("FactSotuv.Sana", "DimSana.Sana", True),
        ("FactSotuv.DokenID", "DimDoken.DokenID", True),
        ("FactSotuv.MahsulotID", "DimMahsulot.MahsulotID", True),
        ("FactSotuv.XodimID", "DimXodim.XodimID", True),
        ("FactSotuv.MijozID", "DimMijoz.MijozID", True),
        # DimDoken -> DimXodim: second filter path DimDoken -> FactSotuv would be ambiguous,
        # Power BI allows only one active path, so this one is kept inactive.
        ("DimXodim.DokenID", "DimDoken.DokenID", False),
    ]
    out = []
    for fr, to, active in rels:
        out.append(f"relationship {tag()}")
        if not active:
            out.append("\tisActive: false")
        out.append(f"\tfromColumn: {fr}")
        out.append(f"\ttoColumn: {to}")
        out.append("")
    write(os.path.join(DEF, "relationships.tmdl"), "\n".join(out))

    # data source path parameter
    p = DATA_FILE.replace("\\", "\\")
    expr = f"""expression FaylYoli = "{p}" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]
	lineageTag: {tag()}

	annotation PBI_ResultType = Text
"""
    write(os.path.join(DEF, "expressions.tmdl"), expr)

    order = list(TABLES) + [MT, FP, WI, KB]
    model = (
        "model Model\n"
        "\tculture: en-US\n"
        "\tdefaultPowerBIDataSourceVersion: powerBI_V3\n"
        "\tsourceQueryCulture: ru-RU\n"
        "\tvalueFilterBehavior: independent\n"
        "\tdataAccessOptions\n"
        "\t\tlegacyRedirects\n"
        "\t\treturnErrorValuesAsNull\n"
        "\n"
        "annotation __PBI_TimeIntelligenceEnabled = 0\n"
        "\n"
        "annotation PBI_ProTooling = [\"DevMode\"]\n"
        "\n"
        "annotation PBI_QueryOrder = [\"FaylYoli\"," + ",".join(f'"{t}"' for t in TABLES) + ",\"" + MT + "\"]\n"
        "\n"
        + "\n".join(f"ref table {q(t)}" for t in order)
        + "\n\nref cultureInfo en-US\n"
    )
    write(os.path.join(DEF, "model.tmdl"), model)

    # stale cache of the empty model
    # keep .pbi/cache.abf: it holds the refreshed data
    print("model written:", len(TABLES) + 4, "tables,", len(M) + 1, "measures,", len(rels), "relationships")


if __name__ == "__main__":
    build()
