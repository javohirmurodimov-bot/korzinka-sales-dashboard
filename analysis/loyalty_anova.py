"""Loyalty effekti: mijoz turi (Kartasiz / Klubkart / Premium) bo'yicha o'rtacha chek farqi.

Natija dashboardga (Mijozlar va xodimlar sahifasi) matn sifatida kiritilgan:
ANOVA F = 0,90; p = 0,41 -> farq statistik ahamiyatsiz.
Ishga tushirish: python analysis/loyalty_anova.py
"""
import os
import sys

import pandas as pd
from scipy import stats

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data", "KORZINKA_Data1.xlsx")


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    x = pd.ExcelFile(DATA)
    sales = pd.read_excel(x, "FactSotuv", usecols=["ChekID", "MijozID", "JamiSumma"])
    customers = pd.read_excel(x, "DimMijoz")

    cheques = sales.groupby("ChekID").agg(Summa=("JamiSumma", "sum"), MijozID=("MijozID", "first"))
    cheques = cheques.merge(customers[["MijozID", "MijozTuri"]], on="MijozID")

    print(cheques.groupby("MijozTuri").Summa.agg(["count", "mean", "std"]).round(0).to_string())
    groups = [g.Summa.values for _, g in cheques.groupby("MijozTuri")]
    f, p = stats.f_oneway(*groups)
    h, p_kw = stats.kruskal(*groups)
    print(f"\nANOVA:          F = {f:.2f}, p = {p:.3f}")
    print(f"Kruskal-Wallis: H = {h:.2f}, p = {p_kw:.3f}")
    print("Xulosa:", "farq ahamiyatsiz (p > 0,05)" if p > 0.05 else "farq ahamiyatli (p <= 0,05)")


if __name__ == "__main__":
    main()
