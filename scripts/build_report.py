"""KORZINKA report generator (PBIR).

Writes 3 pages (Overview, Products, Employees), visuals, bookmarks and buttons
strictly by KORZINKA_TZ section 5-6. Run with Power BI Desktop closed.
"""
import json
import os
import shutil

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RP = os.path.join(ROOT, "powerbi", "Korzinka_Dashboard.Report", "definition")

S_VIS = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.4.0/schema.json"
S_PAGE = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json"
S_PAGES = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json"
S_BM = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/bookmark/1.4.0/schema.json"
S_BMS = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/bookmarksMetadata/1.0.0/schema.json"

MT = "_Measures"
FP = "O'lchov Selektori"
WI = "Narx O'sishi"

W, H = 1920, 1080
BG = "#F4F6F8"
DARK = "#1F2A37"
ACCENT = "#C8102E"
BLUE = "#1F6FB2"
GREEN = "#1E8E3E"


# ---------------------------------------------------------------- expression helpers
def lit(v):
    return {"expr": {"Literal": {"Value": v}}}


def s(text):  # string literal
    return lit("'" + text.replace("'", "''") + "'")


def b(v):
    return lit("true" if v else "false")


def n(v):
    return lit(f"{v}D")


def color(hex_):
    return {"solid": {"color": s(hex_)}}


def col(entity, prop):
    return {"Column": {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}}


def mea(prop, entity=MT):
    return {"Measure": {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}}


def proj(field, display=None, active=None):
    kind = "Column" if "Column" in field else "Measure"
    ent = field[kind]["Expression"]["SourceRef"]["Entity"]
    prop = field[kind]["Property"]
    p = {"field": field, "queryRef": f"{ent}.{prop}", "nativeQueryRef": prop}
    if display:
        p["displayName"] = display
    if active is not None:
        p["active"] = active
    return p


def title(text, size=12):
    return {"title": [{"properties": {"show": b(True), "text": s(text), "fontSize": n(size),
                                      "bold": b(True), "fontColor": color(DARK)}}],
            "subTitle": [{"properties": {"show": b(False)}}]}


def no_title():
    return {"title": [{"properties": {"show": b(False)}}]}


def topn(entity, prop, n_, order_measure):
    """Top-N visual filter on entity[prop] ordered by a measure."""
    return {
        "name": f"topn_{prop}".replace(" ", "_")[:40],
        "field": col(entity, prop),
        "type": "TopN",
        "filter": {
            "Version": 2,
            "From": [
                {"Name": "subquery", "Type": 2, "Expression": {"Subquery": {"Query": {
                    "Version": 2,
                    "From": [{"Name": "d", "Entity": entity, "Type": 0},
                             {"Name": "m", "Entity": MT, "Type": 0}],
                    "Select": [{"Column": {"Expression": {"SourceRef": {"Source": "d"}}, "Property": prop},
                                "Name": "field"}],
                    "OrderBy": [{"Direction": 2, "Expression": {"Measure": {
                        "Expression": {"SourceRef": {"Source": "m"}}, "Property": order_measure}}}],
                    "Top": n_}}}},
                {"Name": "d", "Entity": entity, "Type": 0},
            ],
            "Where": [{"Condition": {"In": {
                "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "d"}}, "Property": prop}}],
                "Table": {"SourceRef": {"Source": "subquery"}}}}}],
        },
    }


def basic_filter(entity, prop, values, name):
    return {
        "name": name,
        "field": col(entity, prop),
        "type": "Categorical",
        "filter": {
            "Version": 2,
            "From": [{"Name": "d", "Entity": entity, "Type": 0}],
            "Where": [{"Condition": {"In": {
                "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "d"}}, "Property": prop}}],
                "Values": [[{"Literal": {"Value": "'" + v.replace("'", "''") + "'"}}] for v in values]}}}],
        },
    }


def exclude_filter(entity, prop, values, name):
    f = basic_filter(entity, prop, values, name)
    cond = f["filter"]["Where"][0]["Condition"]
    f["filter"]["Where"][0]["Condition"] = {"Not": {"Expression": cond}}
    return f


def slicer_filter(entity, prop, value):
    return {"filter": {
        "Version": 2,
        "From": [{"Name": "d", "Entity": entity, "Type": 0}],
        "Where": [{"Condition": {"In": {
            "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "d"}}, "Property": prop}}],
            "Values": [[{"Literal": {"Value": "'" + value.replace("'", "''") + "'"}}]]}}}],
    }}


# ---------------------------------------------------------------- visual builders
class Page:
    def __init__(self, name, display):
        self.name, self.display = name, display
        self.visuals = []
        self.z = 0

    def add(self, name, x, y, w, h, visual, hidden=False, filters=None):
        self.z += 1
        v = {"$schema": S_VIS, "name": name,
             "position": {"x": x, "y": y, "z": self.z * 100, "width": w, "height": h, "tabOrder": self.z * 100},
             "visual": visual}
        if filters:
            v["filterConfig"] = {"filters": filters}
        if hidden:
            v["isHidden"] = True
        self.visuals.append(v)
        return v


def textbox(text, size=20, bold=True, col_=DARK):
    return {"visualType": "textbox",
            "objects": {"general": [{"properties": {"paragraphs": [{"textRuns": [
                {"value": text, "textStyle": {"fontWeight": "bold" if bold else "normal",
                                              "fontSize": f"{size}pt", "color": col_}}]}]}}]},
            "visualContainerObjects": {"background": [{"properties": {"show": b(False)}}]},
            "drillFilterOtherVisuals": True}


MONEY = {"Umumiy Savdo", "Yalpi Foyda", "Simulyatsiya: Yalpi Foyda"}


def card(measure, label=True, size=26, color_measure=None, entity=MT):
    labels = {"fontSize": n(size), "color": color(DARK), "labelDisplayUnits": n(1)}
    field, shown = mea(measure, entity), None
    if measure in MONEY:   # so'm -> "14,18 mlrd so'm" (format string of the (mlrd) measure)
        field, shown = mea(f"{measure} (mlrd)", entity), measure
    if color_measure:
        labels["color"] = {"solid": {"color": {"expr": mea(color_measure)}}}
    return {"visualType": "card",
            "query": {"queryState": {"Values": {"projections": [proj(field, display=shown)]}}},
            "objects": {"labels": [{"properties": labels}],
                        "categoryLabels": [{"properties": {"show": b(label), "fontSize": n(11)}}]},
            "visualContainerObjects": no_title(),
            "drillFilterOtherVisuals": True}


def slicer(entity, prop, header, mode="Basic", single=False, force=False, horizontal=False, preselect=None,
           sync=None):
    sel = {"singleSelect": b(single)}
    if force:
        sel["strictSingleSelect"] = b(True)
    objects = {"data": [{"properties": {"mode": s(mode)}}],
               "selection": [{"properties": sel}],
               "header": [{"properties": {"show": b(True), "text": s(header), "fontColor": color(DARK),
                                          "textSize": n(11)}}],
               "items": [{"properties": {"textSize": n(11)}}]}
    if horizontal:
        objects["general"] = [{"properties": {"orientation": n(1)}}]
    if preselect:
        objects.setdefault("general", [{"properties": {}}])
        objects["general"][0]["properties"]["filter"] = slicer_filter(entity, prop, preselect)
    v = {"visualType": "slicer",
         "query": {"queryState": {"Values": {"projections": [proj(col(entity, prop), active=True)]}},
                   "sortDefinition": {"sort": [{"field": col(entity, prop), "direction": "Ascending"}],
                                      "isDefaultSort": True}},
         "objects": objects,
         "visualContainerObjects": no_title(),
         "drillFilterOtherVisuals": True}
    if sync:
        v["syncGroup"] = {"groupName": sync, "fieldChanges": True, "filterChanges": True}
    return v


def chart(vtype, category, values, ttl, sort_field=None, sort_dir="Descending", labels=False, fparam=False,
          legend=False, extra_objects=None):
    qs = {"Category": {"projections": [proj(category, active=True)]},
          "Y": {"projections": values}}
    if fparam:
        fpar = {"parameterExpr": col(FP, FP), "index": 0, "length": 1}
        if sort_field is not None and sort_dir == "Descending" and "Measure" in sort_field:
            fpar["sortDirection"] = "Descending"
        qs["Y"]["fieldParameters"] = [fpar]
    v = {"visualType": vtype, "query": {"queryState": qs}, "drillFilterOtherVisuals": True,
         "visualContainerObjects": title(ttl)}
    if sort_field is not None:
        v["query"]["sortDefinition"] = {"sort": [{"field": sort_field, "direction": sort_dir}]}
    objects = {"labels": [{"properties": {"show": b(labels)}}],
               "legend": [{"properties": {"show": b(legend)}}]}
    if extra_objects:
        objects.update(extra_objects)
    v["objects"] = objects
    return v


def button(text, link, fill=DARK, font="#FFFFFF"):
    return {"visualType": "actionButton",
            "objects": {
                "icon": [{"properties": {"show": b(False)}},
                         {"properties": {"shapeType": s("blank")}, "selector": {"id": "default"}}],
                "text": [{"properties": {"show": b(True)}},
                         {"properties": {"text": s(text), "fontColor": color(font), "fontSize": n(11),
                                         "bold": b(True)}, "selector": {"id": "default"}}],
                "fill": [{"properties": {"show": b(True)}},
                         {"properties": {"fillColor": color(fill), "transparency": n(0)},
                          "selector": {"id": "default"}}],
                "outline": [{"properties": {"show": b(False)}}]},
            "visualContainerObjects": {"visualLink": [{"properties": link}]},
            "drillFilterOtherVisuals": True}


def nav_link(page):
    return {"show": b(True), "type": s("PageNavigation"), "navigationSection": s(page)}


def bm_link(bm):
    return {"show": b(True), "type": s("Bookmark"), "bookmark": s(bm)}


PAGES = [("overview", "Overview"), ("products", "Products"), ("employees", "Employees"),
         ("drayverlar", "Savdo drayverlari"), ("assortiment", "Assortiment va narx"),
         ("mijozlar", "Mijozlar va xodimlar")]
NAV_W = [118, 118, 118, 168, 178, 196]
TITLES = {"overview": "KORZINKA — Umumiy ko'rinish",
          "products": "KORZINKA — Mahsulot va assortiment tahlili",
          "employees": "KORZINKA — Xodimlar tahlili",
          "drayverlar": "KORZINKA — Savdo drayverlari (chuqur tahlil)",
          "assortiment": "KORZINKA — Assortiment va narx (chuqur tahlil)",
          "mijozlar": "KORZINKA — Mijozlar va xodimlar (chuqur tahlil)"}


def header(p):
    gap = 8
    x = W - 24 - sum(NAV_W) - gap * (len(NAV_W) - 1)
    p.add("hdr_title", 24, 14, x - 40, 56, textbox(TITLES[p.name], 20))
    for (pn, pd), w in zip(PAGES, NAV_W):
        active = pn == p.name
        p.add(f"nav_{pn}", x, 20, w, 44, button(pd, nav_link(pn), fill=ACCENT if active else DARK))
        x += w + gap


# ---------------------------------------------------------------- pages
def overview():
    p = Page("overview", "Overview")
    header(p)
    L = 24            # left panel x
    LW = 210          # left panel width
    X0 = L + LW + 20  # content x
    CW = W - X0 - 24  # content width

    # left panel: slicers Yil, Chorak, Shahar (TZ: chap panel)
    p.add("sl_yil", L, 90, LW, 150, slicer("DimSana", "Yil", "Yil"))
    p.add("sl_chorak", L, 255, LW, 190, slicer("DimSana", "Chorak", "Chorak"))
    p.add("sl_shahar", L, 460, LW, 230, slicer("DimDoken", "Shahar", "Shahar"))

    # top panel: parameter + bookmark buttons
    p.add("sl_param", X0, 82, 640, 76,
          slicer(FP, FP, "O'lchov selektori", single=True, force=True, horizontal=True, preselect="Tushum",
                 sync="olchov"))
    p.add("cd_param", X0 + 660, 82, 300, 76,
          {"visualType": "card",
           "query": {"queryState": {"Values": {
               "projections": [proj(mea("Tanlangan O'lchov (karta)"), display="Tanlangan o'lchov")]}}},
           "objects": {"labels": [{"properties": {"fontSize": n(16), "labelDisplayUnits": n(1),
                                                   "color": color(BLUE)}}],
                       "categoryLabels": [{"properties": {"show": b(True), "fontSize": n(10)}}]},
           "visualContainerObjects": no_title(), "drillFilterOtherVisuals": True})
    bx = W - 24 - 3 * 190 - 2 * 10
    p.add("bt_tushum", bx, 98, 190, 44, button("Tushum ko'rinishi", bm_link("bm_tushum"), fill=BLUE))
    p.add("bt_miqdor", bx + 200, 98, 190, 44, button("Miqdor ko'rinishi", bm_link("bm_miqdor"), fill=BLUE))
    p.add("bt_reset", bx + 400, 98, 190, 44, button("Filtrlarni tozalash", bm_link("bm_reset"), fill="#6B7280"))

    # KPI row: 5 cards + YoY line under each
    kpis = ["Umumiy Savdo", "Cheklar Soni", "O'rtacha Chek", "Chekdagi Tovar Soni", "Foyda Marjasi %"]
    gap = 14
    cw = (CW - gap * 4) / 5
    for i, k in enumerate(kpis):
        x = X0 + i * (cw + gap)
        slug = ["savdo", "cheklar", "ortchek", "tovar", "marja"][i]
        p.add(f"cd_{slug}", x, 166, cw, 102, card(k, size=24))
        p.add(f"cd_{slug}_yoy", x, 266, cw, 48,
              card(f"{k} YoY Matn", label=False, size=11, color_measure=f"{k} YoY Rang"))

    # line chart: monthly dynamic, current vs last year (field parameter + SAMEPERIODLASTYEAR)
    p.add("ln_trend", X0, 322, CW, 340,
          chart("lineChart", col("DimSana", "YilOy"),
                [proj(mea("Umumiy Savdo")), proj(mea("Tanlangan O'lchov LY"), display="O'tgan yil (LY)")],
                "Oylik dinamika: joriy yil va o'tgan yil (tanlangan o'lchov)",
                sort_field=col("DimSana", "YilOy"), sort_dir="Ascending", fparam=True, legend=True))

    # bottom: top-5 stores (bar) + category share (donut); Tushum/Miqdor variants toggled by bookmarks
    half = (CW - 20) / 2
    y3, h3 = 678, H - 678 - 24
    for slug, measure, hidden in [("tushum", "Umumiy Savdo", False), ("miqdor", "Sotilgan Miqdor", True)]:
        lab = "tushum" if slug == "tushum" else "sotilgan miqdor"
        p.add(f"br_top5_{slug}", X0, y3, half, h3,
              chart("clusteredBarChart", col("DimDoken", "DokenNomi"), [proj(mea(measure))],
                    f"Eng yaxshi 5 ta do'kon ({lab})", sort_field=mea(measure), labels=True),
              hidden=hidden, filters=[topn("DimDoken", "DokenNomi", 5, measure)])
        p.add(f"dn_kat_{slug}", X0 + half + 20, y3, half, h3,
              chart("donutChart", col("DimMahsulot", "Kategoriya"), [proj(mea(measure))],
                    f"Kategoriya bo'yicha ulush ({lab})", sort_field=mea(measure), labels=True, legend=True,
                    extra_objects={"labels": [{"properties": {"show": b(True),
                                                              "labelStyle": s("Percent of total")}}]}),
              hidden=hidden)
    return p


def products():
    p = Page("products", "Products")
    header(p)
    X0, CW = 24, W - 48
    # KPI cards (TZ: Umumiy Savdo, Sotilgan Miqdor, O'rtacha Chek, Foyda Marjasi %)
    kpis = ["Umumiy Savdo", "Sotilgan Miqdor", "O'rtacha Chek", "Foyda Marjasi %"]
    kw = 260
    for i, k in enumerate(kpis):
        p.add(f"cd_p{i}", X0 + i * (kw + 14), 86, kw, 104, card(k, size=22))
    # what-if (TZ: ixtiyoriy) on the right
    wx = X0 + 4 * (kw + 14) + 16
    p.add("sl_whatif", wx, 86, 250, 104,
          slicer(WI, WI, "Narx o'sishi (simulyatsiya)", mode="Dropdown", single=True))
    p.add("cd_sim_foyda", wx + 264, 86, 240, 104, card("Simulyatsiya: Yalpi Foyda", size=22))
    p.add("cd_sim_marja", wx + 518, 86, W - 24 - (wx + 518), 104, card("Simulyatsiya: Foyda Marjasi %", size=22))

    y2, h2 = 206, 420
    c3 = (CW - 40) / 3
    p.add("br_kategoriya", X0, y2, c3, h2,
          chart("clusteredBarChart", col("DimMahsulot", "Kategoriya"), [proj(mea("Umumiy Savdo"))],
                "Kategoriya bo'yicha tushum", sort_field=mea("Umumiy Savdo"), labels=True))
    # Top-15 SKU with parameter (synced with Overview selector)
    p.add("sl_param_p", X0 + c3 + 20, y2, c3, 70,
          slicer(FP, FP, "O'lchov selektori", single=True, force=True, horizontal=True, preselect="Tushum",
                 sync="olchov"))
    p.add("br_top15", X0 + c3 + 20, y2 + 76, c3, h2 - 76,
          chart("clusteredBarChart", col("DimMahsulot", "MahsulotNomi"), [proj(mea("Umumiy Savdo"))],
                "Top-15 SKU (tanlangan o'lchov bo'yicha)", sort_field=mea("Umumiy Savdo"),
                labels=True, fparam=True),
          filters=[topn("DimMahsulot", "MahsulotNomi", 15, "Tanlangan O'lchov")])
    p.add("br_brend", X0 + 2 * (c3 + 20), y2, c3, h2,
          chart("clusteredBarChart", col("DimMahsulot", "Brend"), [proj(mea("Umumiy Savdo"))],
                "Brend reytingi (tushum; brendsiz \"-\" tovarlar chiqarilgan)", sort_field=mea("Umumiy Savdo"),
                labels=True),
          filters=[exclude_filter("DimMahsulot", "Brend", ["-"], "f_brendsiz")])

    y3 = y2 + h2 + 16
    h3 = H - y3 - 24
    mw = CW * 0.58
    grad = {"values": [{"properties": {"backColor": {"solid": {"color": {"expr": {"FillRule": {
        "Input": mea("Umumiy Savdo (mln)"),
        "FillRule": {"linearGradient2": {
            "min": {"color": {"Literal": {"Value": "'#FFFFFF'"}}},
            "max": {"color": {"Literal": {"Value": "'#1F6FB2'"}}},
            "nullColoringStrategy": {"strategy": {"Literal": {"Value": "'asZero'"}}}}}}}}}}},
        "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}],
                     "metadata": f"{MT}.Umumiy Savdo (mln)"}}]}
    p.add("mx_doken_kat", X0, y3, mw, h3,
          {"visualType": "pivotTable",
           "query": {"queryState": {
               "Rows": {"projections": [proj(col("DimDoken", "DokenNomi"), active=True)]},
               "Columns": {"projections": [proj(col("DimMahsulot", "Kategoriya"), active=True)]},
               "Values": {"projections": [proj(mea("Umumiy Savdo (mln)"), display="Tushum, mln so'm")]}}},
           "objects": grad,
           "visualContainerObjects": title("Do'kon × Kategoriya (tushum, mln so'm, heatmap)"),
           "drillFilterOtherVisuals": True})
    p.add("ln_kat_trend", X0 + mw + 20, y3, CW - mw - 20, h3,
          chart("lineChart", col("DimSana", "YilOy"), [proj(mea("Umumiy Savdo"))],
                "Oylik trend (kategoriyani tanlang: chapdagi grafikda bosing)",
                sort_field=col("DimSana", "YilOy"), sort_dir="Ascending"))
    return p


def employees():
    p = Page("employees", "Employees")
    header(p)
    X0, CW = 24, W - 48
    kpis = [("Jami Xodimlar", "Jami xodimlar"), ("O'rtacha Staj", "O'rtacha staj"),
            ("Oylik O'sishi %", "O'rtacha oylik o'sishi %"),
            ("Xizmat Ko'rsatilgan Cheklar", "Jami xizmat ko'rsatilgan cheklar")]
    kw = 300
    for i, (k, _) in enumerate(kpis):
        p.add(f"cd_e{i}", X0 + i * (kw + 14), 86, kw, 104, card(k, size=26))
    nx = X0 + 4 * (kw + 14) + 16
    p.add("tx_izoh", nx, 92, W - 24 - nx, 96, textbox(
        "Izoh: staj 2025-12-31 (data oxiri) holatiga hisoblangan. \"Xizmat ko'rsatilgan cheklar\" "
        "xodim ishga kirgan sanadan keyingi sotuvlar bo'yicha (datadagi ~20% qator ishga kirishdan "
        "oldingi sanaga yozilgan).", size=10, bold=False, col_="#4B5563"))

    y2, h2 = 206, 380
    tcols = [col("DimXodim", "IsmFamiliya"), col("DimXodim", "Do'kon"), col("DimXodim", "Lavozim"),
             col("DimXodim", "IshgaKirganSana"), col("DimXodim", "Staj (Yil)")]
    tdisp = ["F.I.Sh", "Do'kon", "Lavozim", "Ishga kirgan sana", "Staj (yil)"]
    tms = [("O'rtacha Birinchi Oylik", "Birinchi oylik"), ("O'rtacha Joriy Oylik", "Joriy oylik"),
           ("Oylik O'sishi %", "O'sish %"), ("Xizmat Ko'rsatilgan Cheklar", "Xizmat ko'rsatgan cheklar")]
    projs = [proj(c, display=d) for c, d in zip(tcols, tdisp)] + [proj(mea(m), display=d) for m, d in tms]
    p.add("tb_xodimlar", X0, y2, CW, h2,
          {"visualType": "tableEx",
           "query": {"queryState": {"Values": {"projections": projs}},
                     "sortDefinition": {"sort": [{"field": col("DimXodim", "Staj (Yil)"),
                                                  "direction": "Descending"}]}},
           "visualContainerObjects": title("Xodimlar jadvali"),
           "drillFilterOtherVisuals": True})

    y3 = y2 + h2 + 16
    h3 = H - y3 - 24
    c3 = (CW - 40) / 3
    p.add("br_oylik", X0, y3, c3, h3,
          chart("clusteredBarChart", col("DimXodim", "Lavozim"),
                [proj(mea("O'rtacha Birinchi Oylik"), display="Birinchi oylik"),
                 proj(mea("O'rtacha Joriy Oylik"), display="Joriy oylik")],
                "Birinchi vs joriy oylik (lavozim bo'yicha, o'rtacha)", sort_field=mea("O'rtacha Joriy Oylik"),
                legend=True))
    p.add("cl_staj", X0 + c3 + 20, y3, c3, h3,
          chart("clusteredColumnChart", col("DimXodim", "Staj Guruhi"), [proj(mea("Jami Xodimlar"))],
                "Staj taqsimoti (xodimlar soni)", sort_field=col("DimXodim", "Staj Guruhi"),
                sort_dir="Ascending", labels=True))
    p.add("br_kassir", X0 + 2 * (c3 + 20), y3, c3, h3,
          chart("clusteredBarChart", col("DimXodim", "Xodim"), [proj(mea("Xizmat Ko'rsatilgan Cheklar"))],
                "Top-10 kassir (xizmat ko'rsatilgan cheklar)", sort_field=mea("Xizmat Ko'rsatilgan Cheklar"),
                labels=True),
          filters=[basic_filter("DimXodim", "Lavozim", ["Kassir"], "f_kassir"),
                   topn("DimXodim", "Xodim", 10, "Xizmat Ko'rsatilgan Cheklar")])
    return p


# ---------------------------------------------------------------- Chuqur tahlil (TZ dan tashqari, kelishilgan)
XB = "#EAF2FB"
KB = "Ko'prik Bosqich"


def xulosa(text, size=11):
    return {"visualType": "textbox",
            "objects": {"general": [{"properties": {"paragraphs": [{"textRuns": [
                {"value": "Xulosa: ", "textStyle": {"fontWeight": "bold", "fontSize": f"{size}pt", "color": DARK}},
                {"value": text, "textStyle": {"fontSize": f"{size}pt", "color": DARK}}]}]}}]},
            "visualContainerObjects": {"background": [{"properties": {"show": b(True), "color": color(XB),
                                                                      "transparency": n(0)}}]},
            "drillFilterOtherVisuals": True}


def fx_color(measure):
    return {"solid": {"color": {"expr": mea(measure)}}}


def all_rows():
    return {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}


def combo(category, cols, lines, ttl, sort_field=None, sort_dir="Ascending", fill_measure=None, legend=True,
          labels=True, line_labels=True, series=None, series_colors=None, sec_end=None):
    qs = {"Category": {"projections": [proj(category, active=True)]},
          "Y": {"projections": cols}, "Y2": {"projections": lines}}
    if series is not None:
        qs["Series"] = {"projections": [proj(series)]}
    axis = {"start": n(0), "secStart": n(0), "secShow": b(True), "labelDisplayUnits": n(1),
            "secLabelDisplayUnits": n(1)}
    if sec_end is not None:
        axis["secEnd"] = n(sec_end)
    lab = [{"properties": {"show": b(labels), "labelDisplayUnits": n(1)}}]
    if not line_labels:
        lab += [{"properties": {"showSeries": b(False)}, "selector": {"metadata": l["queryRef"]}} for l in lines]
    v = {"visualType": "lineStackedColumnComboChart" if series is not None else "lineClusteredColumnComboChart",
         "query": {"queryState": qs},
         "visualContainerObjects": title(ttl), "drillFilterOtherVisuals": True,
         "objects": {"labels": lab, "valueAxis": [{"properties": axis}],
                     "legend": [{"properties": {"show": b(legend), "position": s("Top")}}]}}
    if series_colors:
        ent, prop = series["Column"]["Expression"]["SourceRef"]["Entity"], series["Column"]["Property"]
        v["objects"]["dataPoint"] = [
            {"properties": {"fill": color(c_)},
             "selector": {"data": [{"scopeId": {"Comparison": {"ComparisonKind": 0, "Left": col(ent, prop),
                                                                "Right": {"Literal": {"Value": f"'{val}'"}}}}}]}}
            for val, c_ in series_colors]
    if sort_field is not None:
        v["query"]["sortDefinition"] = {"sort": [{"field": sort_field, "direction": sort_dir}]}
    if fill_measure:
        v["objects"]["dataPoint"] = [{"properties": {"fill": fx_color(fill_measure)}, "selector": all_rows()}]
    return v


def table(projs, ttl, sort_field=None, sort_dir="Descending", size=11, extra=None):
    v = {"visualType": "tableEx",
         "query": {"queryState": {"Values": {"projections": projs}}},
         "objects": {"values": [{"properties": {"fontSize": n(size)}}],
                     "columnHeaders": [{"properties": {"fontSize": n(size), "bold": b(True)}}],
                     "total": [{"properties": {"totals": b(False)}}]},
         "visualContainerObjects": title(ttl), "drillFilterOtherVisuals": True}
    if sort_field is not None:
        v["query"]["sortDefinition"] = {"sort": [{"field": sort_field, "direction": sort_dir}]}
    if extra:
        for k, val in extra.items():
            v["objects"].setdefault(k, []).extend(val)
    return v


def drayverlar():
    p = Page("drayverlar", "Savdo drayverlari")
    header(p)
    LX, LW, RX = 24, 900, 944
    RW = W - 24 - RX
    # 1) tushum ko'prigi: cheklar soni x o'rtacha chek
    p.add("wf_koprik", LX, 86, LW, 470,
          {"visualType": "waterfallChart",
           "query": {"queryState": {"Category": {"projections": [proj(col(KB, "Bosqich"), active=True)]},
                                    "Y": {"projections": [proj(mea("Ko'prik Qiymati (mln)"),
                                                               display="Tushum, mln so'm")]}},
                     "sortDefinition": {"sort": [{"field": col(KB, "Bosqich"), "direction": "Ascending"}]}},
           "objects": {"labels": [{"properties": {"show": b(True), "labelDisplayUnits": n(1)}}],
                       "valueAxis": [{"properties": {"labelDisplayUnits": n(1)}}],
                       "legend": [{"properties": {"show": b(False)}}],
                       "sentimentColors": [{"properties": {"increaseFill": color(BLUE),
                                                           "decreaseFill": color("#D9480F"),
                                                           "totalFill": color(DARK)}}]},
           "visualContainerObjects": title("Tushum ko'prigi 2024 → 2025, mln so'm: tushum = cheklar soni × "
                                           "o'rtacha chek (Total = 2025 tushumi)"),
           "drillFilterOtherVisuals": True})
    p.add("tx_koprik", LX, 564, LW, 84, xulosa(
        "2025 tushumi 5 292 mln so'm (+12,5%). O'sishning 562 mln so'mi (96%) cheklar soni ortgani hisobiga, "
        "o'rtacha chek hisobiga atigi 23 mln so'm. Savat kattalashmayapti: o'sishning keyingi manbai "
        "o'rtacha chek (cross-sell, to'plam takliflari)."))
    # 2) hafta kunlari
    p.add("cb_hafta", LX, 662, LW, 300,
          combo(col("DimSana", "HaftaKuniNomi"),
                [proj(mea("Kunlik O'rtacha Cheklar"), display="Kunlik o'rtacha cheklar")],
                [proj(mea("O'rtacha Chek"), display="O'rtacha chek")],
                "Hafta kunlari: kunlik o'rtacha cheklar (ustun) va o'rtacha chek (chiziq), 2023–2025",
                sort_field=col("DimSana", "HaftaKuniNomi"), fill_measure="Hafta Kuni Rangi", line_labels=False))
    p.add("tx_hafta", LX, 970, LW, 86, xulosa(
        "Shanba–yakshanba kuniga o'rtacha 47 chek, ish kunlari 37 (+26%). O'rtacha chek bir xil: dam olish "
        "kunlari ko'proq mijoz keladi, ko'proq xarid qilmaydi. Shanba–yakshanba kassir smenasini kuchaytirish, "
        "zaxirani juma kuni to'ldirish."))
    # 3) do'konlar formatiga nisbatan
    cw = (RW - 2 * 14) / 3
    for i, (m, lab, c_) in enumerate([("Do'konlar: Oldinda", "Formatidan oldinda", BLUE),
                                      ("Do'konlar: Teng", "Formatiga teng", "#4B5563"),
                                      ("Do'konlar: Orqada", "Formatidan orqada", "#D9480F")]):
        v = card(m, size=22)
        v["objects"]["labels"][0]["properties"]["color"] = color(c_)
        v["query"]["queryState"]["Values"]["projections"][0]["displayName"] = lab
        p.add(f"cd_holat{i}", RX + i * (cw + 14), 86, cw, 100, v)
    farq = f"{MT}.Formatga Nisbatan (p.)"
    bars = {"columnFormatting": [{"properties": {"dataBars": {
        "positiveColor": color(BLUE), "negativeColor": color("#D9480F"), "axisColor": color(DARK),
        "reverseDirection": b(False), "hideText": b(False)}}, "selector": {"metadata": farq}}],
        "values": [{"properties": {"fontColor": fx_color("Holat Rangi")},
                    "selector": {**all_rows(), "metadata": f"{MT}.Holat"}}]}
    projs = [proj(col("DimDoken", "DokenNomi"), display="Do'kon"), proj(col("DimDoken", "Format"), display="Format"),
             proj(mea("Umumiy Savdo YoY %"), display="O'sish %"),
             proj(mea("Format O'sishi %"), display="Formati o'sishi"),
             proj(mea("Formatga Nisbatan (p.)"), display="Farq, punkt"),
             proj(mea("Cheklar Soni YoY %"), display="Cheklar %"),
             proj(mea("O'rtacha Chek YoY %"), display="O'rtacha chek %"),
             proj(mea("Holat"), display="Holat")]
    p.add("tb_dokon", RX, 196, RW, 546,
          table(projs, "Do'kon o'sishi o'z formatiga nisbatan (2025 vs 2024)",
                sort_field=mea("Formatga Nisbatan (p.)"), size=11, extra=bars))
    p.add("tx_punkt", RX, 748, RW, 64, textbox(
        "Punkt = do'kon o'sishi − formatining (Giper / Super / Mini) o'sishi. Chegara ±1σ = ±5,3 punkt: "
        "do'konlar farqining standart og'ishi; undan kichik farq tasodifiy tebranish hisoblanadi.",
        size=10, bold=False, col_="#4B5563"))
    p.add("tx_dokon", RX, 820, RW, 236, xulosa(
        "Mirobod (minimarket) formatidan +8,9 p. oldinda: cheklar +15,1%. Andijon (−10,9 p.): cheklar atigi "
        "+1,8%, savat joyida — mijozlar oqimi to'xtagan; yechim — mijoz jalb qilish (reklama, joylashuv, "
        "raqobatchilar tahlili). Beruniy (−10,5 p., tushum −3,8%): cheklar +1,4%, o'rtacha chek −5,1%; lekin "
        "2024 da chek g'ayrioddiy baland edi (338 ming, tarmoqda eng yuqori), 2025 da me'yorga (321 ming) "
        "qaytdi — asosiy muammo bu yerda ham yangi mijoz kelmasligi. Barcha do'konlarda yalpi marja "
        "23,8–24,0%: o'sish chegirma hisobiga emas.", size=12))
    return p


def assortiment():
    p = Page("assortiment", "Assortiment va narx")
    header(p)
    LX, LW, RX = 24, 900, 944
    RW = W - 24 - RX
    ref = lambda m, nm: [{"properties": {"show": b(True), "value": {"expr": mea(m)}, "displayName": s(nm),
                                         "lineColor": color("#6B7280"), "style": s("dashed"),
                                         "transparency": n(0), "dataLabelShow": b(True)},
                          "selector": {"id": "1"}}]
    p.add("sc_kvadrant", LX, 86, LW, 790,
          {"visualType": "scatterChart",
           "query": {"queryState": {
               "Category": {"projections": [proj(col("DimMahsulot", "Kategoriya"), active=True)]},
               "X": {"projections": [proj(mea("Umumiy Savdo (mln)"), display="Tushum, mln so'm")]},
               "Y": {"projections": [proj(mea("Foyda Marjasi %"), display="Foyda marjasi")]}}},
           "objects": {"categoryLabels": [{"properties": {"show": b(True), "fontSize": n(11)}}],
                       "bubbles": [{"properties": {"bubbleSize": n(10)}}],
                       "xAxisReferenceLine": ref("O'rtacha Kategoriya Tushumi (mln)", "O'rtacha tushum"),
                       "y1AxisReferenceLine": ref("Tarmoq Marjasi %", "Tarmoq marjasi")},
           "visualContainerObjects": title("Rentabellik kvadranti: kategoriya tushumi × foyda marjasi "
                                           "(chiziqlar: o'rtacha tushum 1 289 mln, tarmoq marjasi 23,9%)"),
           "drillFilterOtherVisuals": True})
    p.add("tx_kvadrant", LX, 884, LW, 172, xulosa(
        "Go'sht eng ko'p tushum beradi (2 954 mln), lekin marjasi 18,5% — tarmoqdan (23,9%) past: oqim tovari, "
        "narx yoki yetkazib beruvchi shartini ko'rib chiqish kerak. Meva-sabzavot eng foydali (33,7%), ammo "
        "tushumi o'rtachadan past: javon joyi va aksiyani shu yerga. Non (29,9%) — yagona \"yulduz\": ham ko'p "
        "sotiladi, ham foydali. Bolalar mahsulotlari ikkala ko'rsatkichda past (619 mln, 18,0%).", size=12))
    # ABC + Pareto
    p.add("cb_pareto", RX, 86, RW, 360,
          combo(col("DimMahsulot", "MahsulotNomi"), [proj(mea("Umumiy Savdo (mln)"), display="Tushum, mln so'm")],
                [proj(mea("Jamg'arma Ulush %"), display="Jamg'arma ulush")],
                "ABC va Pareto: 60 SKU tushum bo'yicha (ustun: tushum, chiziq: jamg'arma ulush)",
                sort_field=mea("Umumiy Savdo (mln)"), sort_dir="Descending", labels=False,
                series=col("DimMahsulot", "ABC Sinf"),
                series_colors=[("A", BLUE), ("B", "#8DB6DD"), ("C", "#B8BFC7")]))
    abc = [proj(col("DimMahsulot", "ABC Sinf"), display="Sinf"), proj(mea("SKU Soni"), display="SKU"),
           proj(mea("Tushum Ulushi %"), display="Tushum ulushi"), proj(mea("Foyda Marjasi %"), display="Marja")]
    p.add("tb_abc", RX, 454, 420, 210,
          table(abc, "ABC guruhlari", sort_field=col("DimMahsulot", "ABC Sinf"), sort_dir="Ascending", size=12))
    p.add("tx_abc", RX + 432, 454, RW - 432, 210, xulosa(
        "20/80 qoidasi ishlamaydi: tushumning 79% ini 31 SKU (52%) beradi — assortiment tekis. C guruhi "
        "(12 SKU, 5,5% tushum) eng yuqori marjali (38,7%): ularni qisqartirish emas, ko'proq sotish kerak."))
    # chegirma
    p.add("cb_chegirma", RX, 676, 600, 380,
          combo(col("FactSotuv", "Chegirma Darajasi"),
                [proj(mea("Qatordagi O'rtacha Miqdor"), display="Qatordagi o'rtacha miqdor")],
                [proj(mea("Foyda Marjasi %"), display="Foyda marjasi")],
                "Chegirma darajasi: miqdor (ustun) va marja (chiziq)",
                sort_field=col("FactSotuv", "Chegirma Darajasi"), sec_end=0.3))
    v = card("Chegirma Summasi (mln)", size=20)
    v["query"]["queryState"]["Values"]["projections"][0]["displayName"] = "3 yilda berilgan chegirma"
    p.add("cd_chegirma", RX + 614, 676, RW - 614, 104, v)
    p.add("tx_chegirma", RX + 614, 788, RW - 614, 268, xulosa(
        "Chegirma 5% dan 20% gacha oshganda qatordagi miqdor o'zgarmaydi (1,66–1,67), marja esa 24,7% dan "
        "6,0% gacha tushadi. 164 mln so'm chegirma sotuvni oshirmagan. Umumiy chegirmani to'xtatib, faqat "
        "sekin sotiladigan va muddati yaqin tovarlarga maqsadli chegirma berish."))
    return p


def mijozlar():
    p = Page("mijozlar", "Mijozlar va xodimlar")
    header(p)
    LX, LW, RX = 24, 900, 944
    RW = W - 24 - RX
    # loyalty
    p.add("cb_loyalty", LX, 86, 600, 380,
          combo(col("DimMijoz", "MijozTuri"), [proj(mea("O'rtacha Chek"), display="O'rtacha chek")],
                [proj(mea("Tashrif Chastotasi"), display="Tashriflar (3 yil, 1 mijozga)")],
                "Loyalty effekti: mijoz turi bo'yicha o'rtacha chek va tashriflar",
                sort_field=col("DimMijoz", "MijozTuri")))
    v = card("Loyalty Ulushi %", size=24)
    v["query"]["queryState"]["Values"]["projections"][0]["displayName"] = "Tushumda kartali mijozlar ulushi"
    p.add("cd_loyalty", LX + 614, 86, LW - 614, 104, v)
    p.add("tx_anova", LX + 614, 198, LW - 614, 268, textbox(
        "ANOVA (Python, scipy): o'rtacha chek uch guruhda — F = 0,90; p = 0,41. p > 0,05: farq statistik "
        "ahamiyatsiz. Skript: analysis/loyalty_anova.py", size=11, bold=False, col_="#374151"))
    p.add("tx_loyalty", LX, 474, LW, 110, xulosa(
        "Klubkart, Premium va kartasiz mijozlarning o'rtacha chegi (321–324 ming), tashriflari (5,5) va chekdagi "
        "tovari (7,5) bir xil. Tushumning 54,4% i kartali mijozlardan, lekin karta xarid xulqini o'zgartirmayapti. "
        "Yechim: umumiy bonus o'rniga shaxsiy takliflar (xarid tarixiga qarab)."))
    # staj va oylik o'sishi
    p.add("sc_staj", LX, 598, 560, 368,
          {"visualType": "scatterChart",
           "query": {"queryState": {
               "Category": {"projections": [proj(col("DimXodim", "Xodim"), active=True)]},
               "Series": {"projections": [proj(col("DimXodim", "Lavozim"))]},
               "X": {"projections": [proj(mea("Staj (xodim)"), display="Staj, yil")]},
               "Y": {"projections": [proj(mea("Oylik O'sishi (xodim)"), display="Oylik o'sishi")]}}},
           "objects": {"legend": [{"properties": {"show": b(True), "position": s("Top")}}]},
           "visualContainerObjects": title("Staj va oylik o'sishi (275 xodim), r = 0,87"),
           "drillFilterOtherVisuals": True})
    p.add("br_lavozim", LX + 574, 598, LW - 574, 368,
          chart("clusteredBarChart", col("DimXodim", "Lavozim"),
                [proj(mea("Yillik Oylik O'sishi (p.)"), display="Yillik o'sish, punkt")],
                "Har yil staj uchun oylik o'sishi, punkt", sort_field=mea("Yillik Oylik O'sishi (p.)"),
                labels=True))
    p.add("tx_staj", LX, 974, LW, 82, xulosa(
        "Oylik o'sishi stajga qat'iy bog'liq (r = 0,87): har yil ≈ +7,4 punkt. Kassa administratorlari yiliga "
        "+5,9 p. — o'zlari boshqaradigan kassirlardan (+7,1 p.) ham past: ularning oylik siyosatini qayta ko'rish.",
        size=10))
    # RFM
    rfm = [proj(col("DimMijoz", "RFM Segment"), display="Segment"), proj(mea("RFM Mijozlar"), display="Mijozlar"),
           proj(mea("RFM Tushum Ulushi %"), display="Tushum ulushi"),
           proj(mea("O'rtacha Oxirgi Xarid (kun)"), display="Oxirgi xariddan, kun"),
           proj(mea("O'rtacha Tashriflar"), display="Tashriflar (3 yil)")]
    p.add("tb_rfm", RX, 86, RW, 280,
          table(rfm, "RFM segmentlari (faqat kartali mijozlar, Kartasiz chiqarilgan)",
                sort_field=col("DimMijoz", "RFM Segment"), sort_dir="Ascending", size=12),
          filters=[basic_filter("DimMijoz", "RFM Segment",
                                ["Chempionlar", "Sodiq", "Istiqbolli", "Xavf ostida", "Yo'qotilgan"], "f_rfm")])
    p.add("tx_rfm", RX, 374, RW, 100, xulosa(
        "\"Xavf ostida\" — 529 mijoz: ilgari tez-tez kelgan (o'rtacha 7 tashrif), lekin 265 kundan beri xarid "
        "qilmagan; kartali tushumning 15,5% i. Qaytarish kampaniyasi (SMS, shaxsiy chegirma) birinchi navbatda "
        "shularga. Chempionlar (733) — 25,6% tushum: ularni ushlab qolish."))
    # yangi va qaytgan mijozlar
    p.add("cl_mijoz", RX, 486, RW, 440,
          chart("columnChart", col("DimSana", "YilChorak"),
                [proj(mea("Yangi Kartali Mijozlar"), display="Yangi"),
                 proj(mea("Qaytgan Kartali Mijozlar"), display="Qaytgan")],
                "Faol kartali mijozlar choraklar bo'yicha: yangi va qaytgan",
                sort_field=col("DimSana", "YilChorak"), sort_dir="Ascending", labels=True, legend=True))
    p.add("tx_mijoz", RX, 934, RW, 122, xulosa(
        "Faol kartali mijozlar 1 469 dan 1 753 ga o'sdi, lekin deyarli hammasi qaytgan mijozlar: yangi mijozlar "
        "choragiga 1 469 dan 15 gacha kamaydi. O'sish mavjud mijozlar tez-tez kelganidan (yiliga 2,15 → 2,33 "
        "tashrif). Yangi mijoz jalb qilish to'xtagan — bu keyingi yillar o'sishi uchun asosiy xavf."))
    return p


# ---------------------------------------------------------------- bookmarks (TZ 6)
def bookmarks(ov):
    toggles = ["br_top5_tushum", "br_top5_miqdor", "dn_kat_tushum", "dn_kat_miqdor"]
    vtype = {v["name"]: v["visual"]["visualType"] for v in ov.visuals}

    def toggle_bm(name, display, show):
        vc = {}
        for t in toggles:
            sv = {"visualType": vtype[t], "objects": {}}
            if show not in t:
                sv["display"] = {"mode": "hidden"}
            vc[t] = {"singleVisual": sv}
        return {"$schema": S_BM, "displayName": display, "name": name,
                "options": {"applyOnlyToTargetVisuals": True, "targetVisualNames": toggles,
                            "suppressData": True, "suppressActiveSection": True},
                "explorationState": {"version": "1.3", "activeSection": "overview",
                                     "sections": {"overview": {"visualContainers": vc}}}}

    slicers = ["sl_yil", "sl_chorak", "sl_shahar"]
    vc = {sl: {"singleVisual": {"visualType": "slicer", "objects": {}}} for sl in slicers}
    vc["sl_param"] = {"singleVisual": {"visualType": "slicer", "objects": {"merge": {"general": [
        {"properties": {"filter": slicer_filter(FP, FP, "Tushum")}}]}}}}
    reset = {"$schema": S_BM, "displayName": "Reset (filtrlarni tozalash)", "name": "bm_reset",
             "options": {"applyOnlyToTargetVisuals": True, "targetVisualNames": slicers + ["sl_param"],
                         "suppressDisplay": True, "suppressActiveSection": True},
             "explorationState": {"version": "1.3", "activeSection": "overview",
                                  "sections": {"overview": {"visualContainers": vc}}}}
    return [toggle_bm("bm_tushum", "Tushum ko'rinishi", "tushum"),
            toggle_bm("bm_miqdor", "Miqdor ko'rinishi", "miqdor"), reset]


# ---------------------------------------------------------------- write
def dump(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
        f.write("\n")


def build():
    pdir = os.path.join(RP, "pages")
    if os.path.isdir(pdir):
        shutil.rmtree(pdir)
    bdir = os.path.join(RP, "bookmarks")
    if os.path.isdir(bdir):
        shutil.rmtree(bdir)

    pages = [overview(), products(), employees(), drayverlar(), assortiment(), mijozlar()]
    for p in pages:
        dump(os.path.join(pdir, p.name, "page.json"), {
            "$schema": S_PAGE, "name": p.name, "displayName": p.display, "displayOption": "FitToPage",
            "height": H, "width": W,
            "objects": {"background": [{"properties": {"color": color(BG), "transparency": n(0)}}]}})
        for v in p.visuals:
            dump(os.path.join(pdir, p.name, "visuals", v["name"], "visual.json"), v)
    dump(os.path.join(pdir, "pages.json"), {"$schema": S_PAGES, "pageOrder": [p.name for p in pages],
                                            "activePageName": "overview"})
    bms = bookmarks(pages[0])
    for bm in bms:
        dump(os.path.join(bdir, f"{bm['name']}.bookmark.json"), bm)
    dump(os.path.join(bdir, "bookmarks.json"), {"$schema": S_BMS, "items": [{"name": bm["name"]} for bm in bms]})
    print("report written:", len(pages), "pages,", sum(len(p.visuals) for p in pages), "visuals,",
          len(bms), "bookmarks")


if __name__ == "__main__":
    build()
