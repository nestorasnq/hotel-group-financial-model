"""The same maths as the Excel workbook, written again in plain Python.

check_excel.py compares every Excel result with these functions, so a wrong
formula in Excel (or a wrong line here) shows up as a mismatch.
Step 1: hotel KPIs. Step 2: the hotel P&L and its checks.
Step 3: fixed assets, the depreciation journal entry, working capital and ROCE.
Step 4: due diligence: adjusted EBITDA, net debt and debt-like items, the multiple and the price bridge.
Step 5: the 2026 budget and forecast from real economic data, and the variance (volume and price)."""
import csv
import copy

HOTELS = ["City", "Resort", "Island"]
COST_LINES = ["Staff costs", "Food and beverage cost", "Utilities and energy", "Sales and marketing",
              "Repairs and maintenance", "Other operating costs"]


def read_csv(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def load_inputs(folder="data"):
    """Every input the workbook uses, read from the CSV files."""
    return {
        "hotels": read_csv(f"{folder}/hotels.csv"),
        "ledger": read_csv(f"{folder}/ledger_extract.csv"),
        "mapping": read_csv(f"{folder}/account_mapping.csv"),
        "contract": read_csv(f"{folder}/management_agreement.csv"),
        "assets": read_csv(f"{folder}/fixed_assets.csv"),
        "balances": read_csv(f"{folder}/balances_2025.csv"),
        "dd_adjustments": read_csv(f"{folder}/dd_adjustments.csv"),
        "net_debt": read_csv(f"{folder}/net_debt_2025.csv"),
        "multiple": read_csv(f"{folder}/multiple.csv"),
        "assumptions": read_csv(f"{folder}/economic_assumptions.csv"),
        "year_end": 2025,
    }


# ---------------------------------------------------------------- Step 1
def step1_kpis(inp):
    out = {}
    for h in inp["hotels"]:
        available = int(h["rooms"]) * int(h["days_open"])
        sold = available * float(h["occupancy"])
        revenue = sold * float(h["adr_eur"])
        out[h["hotel"]] = {"Available": available, "Sold": sold, "Rooms revenue": revenue,
                           "RevPAR": revenue / available}
    a = sum(v["Available"] for v in out.values())
    s = sum(v["Sold"] for v in out.values())
    r = sum(v["Rooms revenue"] for v in out.values())
    out["Group"] = {"Available": a, "Sold": s, "Rooms revenue": r,
                    "Occupancy": s / a, "ADR": r / s, "RevPAR": r / a}
    return out


# ---------------------------------------------------------------- Step 2
def step2_pnl(inp, kpis):
    mapping = {m["account"]: m["pnl_line"] for m in inp["mapping"]}
    terms = {t["term"]: float(t["value"]) for t in inp["contract"]}
    seen, dups, unmapped, totals = set(), [], [], {}
    for r in inp["ledger"]:
        key = (r["hotel"], r["account"])
        if key in seen:                      # one line per hotel and account
            dups.append(r)
            continue
        seen.add(key)
        line = mapping.get(r["account"])
        if line is None:
            unmapped.append(r)
            continue
        totals[(r["hotel"], line)] = totals.get((r["hotel"], line), 0.0) + float(r["amount_eur"])
    pnl = {}
    for h in HOTELS:
        g = lambda line: totals.get((h, line), 0.0)
        rev = g("Rooms revenue") + g("F&B and other revenue")
        opex = sum(g(c) for c in COST_LINES)
        gop = rev - opex
        fee = g("Management fee")
        ebitda = gop - fee
        pnl[h] = {"Rooms revenue": g("Rooms revenue"), "F&B and other revenue": g("F&B and other revenue"),
                  "Total revenue": rev, **{c: g(c) for c in COST_LINES}, "Total operating costs": opex,
                  "GOP (gross operating profit)": gop, "GOP margin": gop / rev if rev else 0,
                  "Management fee (as invoiced)": fee, "EBITDA": ebitda, "EBITDA margin": ebitda / rev if rev else 0,
                  "Depreciation": g("Depreciation"), "EBIT": ebitda - g("Depreciation")}
    grp = {k: sum(pnl[h][k] for h in HOTELS) for k in pnl["City"]}
    grp["GOP margin"] = grp["GOP (gross operating profit)"] / grp["Total revenue"]
    grp["EBITDA margin"] = grp["EBITDA"] / grp["Total revenue"]
    pnl["Group"] = grp
    for h in HOTELS + ["Group"]:
        pnl[h]["Share of group GOP"] = pnl[h]["GOP (gross operating profit)"] / grp["GOP (gross operating profit)"]
    fee_contract = {h: terms["base_fee_pct_of_revenue"] * pnl[h]["Total revenue"]
                    + terms["incentive_fee_pct_of_gop"] * pnl[h]["GOP (gross operating profit)"] for h in HOTELS}
    checks = {
        "1a": len(unmapped),
        "1b": 0.0 if not unmapped else -sum(float(u["amount_eur"]) for u in unmapped),
        "2a": len(dups),
        "2b": sum(float(d["amount_eur"]) for d in dups),
        "2c": int(dups[0]["line"]) if dups else "none",
        "3": {h: pnl[h]["Rooms revenue"] - kpis[h]["Rooms revenue"] for h in HOTELS},
        "4a": fee_contract,
        "4b": {h: pnl[h]["Management fee (as invoiced)"] for h in HOTELS},
        "4c": {h: pnl[h]["Management fee (as invoiced)"] - fee_contract[h] for h in HOTELS},
        "4d": {h: pnl[h]["EBITDA"] + pnl[h]["Management fee (as invoiced)"] - fee_contract[h] for h in HOTELS},
        "fee_parts": {h: {"Base fee": terms["base_fee_pct_of_revenue"] * pnl[h]["Total revenue"],
                          "Incentive fee": terms["incentive_fee_pct_of_gop"] * pnl[h]["GOP (gross operating profit)"],
                          "Fee per contract": fee_contract[h]} for h in HOTELS},
    }
    return pnl, checks


# ---------------------------------------------------------------- Step 3
def step3_assets(inp):
    year = inp["year_end"]
    register, by_hotel = [], {h: {"Cost": 0.0, "Depreciation 2025": 0.0, "Depreciation so far": 0.0,
                                  "Net book value": 0.0} for h in HOTELS}
    for a in inp["assets"]:
        cost, life, start = float(a["cost_eur"]), int(a["useful_life_years"]), int(a["in_use_from_year"])
        years = year - start + 1
        per_year = cost / life if life else 0.0
        so_far = min(per_year * years, cost)
        nbv = cost - so_far
        register.append({"hotel": a["hotel"], "asset": a["asset"], "Years in use": years,
                         "Depreciation per year": per_year, "Depreciation so far": so_far, "Net book value": nbv})
        b = by_hotel[a["hotel"]]
        b["Cost"] += cost; b["Depreciation 2025"] += per_year; b["Depreciation so far"] += so_far; b["Net book value"] += nbv
    by_hotel["Group"] = {k: sum(by_hotel[h][k] for h in HOTELS) for k in by_hotel["City"]}
    je = {"debits": by_hotel["Group"]["Depreciation 2025"], "credits": by_hotel["Group"]["Depreciation 2025"]}
    return register, by_hotel, je


def step3_returns(inp, pnl, by_hotel):
    bal = {b["hotel"]: b for b in inp["balances"]}
    out = {}
    for h in HOTELS + ["Group"]:
        if h == "Group":
            ar = sum(float(bal[x]["receivables_eur"]) for x in HOTELS)
            inv = sum(float(bal[x]["inventory_eur"]) for x in HOTELS)
            ap = sum(float(bal[x]["payables_eur"]) for x in HOTELS)
        else:
            ar, inv, ap = (float(bal[h]["receivables_eur"]), float(bal[h]["inventory_eur"]), float(bal[h]["payables_eur"]))
        p = pnl[h]
        rev, fb, supp = p["Total revenue"], p["Food and beverage cost"], p["Total operating costs"] - p["Staff costs"]
        wc = ar + inv - ap
        dso, dio, dpo = ar / rev * 365, inv / fb * 365, ap / supp * 365
        ce = by_hotel[h]["Net book value"] + wc
        out[h] = {"Receivables (€)": ar, "Inventory: food and drink (€)": inv, "Payables to suppliers (€)": ap,
                  "Working capital (€)": wc, "Revenue (€)": rev, "Food and beverage cost (€)": fb,
                  "Supplier costs (€)": supp, "DSO: days customers take to pay": dso,
                  "DIO: days stock sits": dio, "DPO: days we take to pay": dpo, "Cash cycle (days)": dso + dio - dpo,
                  "EBIT (€)": p["EBIT"], "Net book value (€)": by_hotel[h]["Net book value"],
                  "Capital employed (€)": ce, "ROCE": p["EBIT"] / ce}
    return out


# ---------------------------------------------------------------- Step 4
def step4_due_diligence(inp, pnl, checks):
    """Reported -> adjusted EBITDA, net debt, the multiple and the price for the shares."""
    adj = {key: {h: 0.0 for h in HOTELS} for key in ("b", "c")}
    kind_key = {"one-off": "b", "missing": "c"}
    for a in inp["dd_adjustments"]:
        adj[kind_key[a["kind"]]][a["hotel"]] += float(a["amount_eur"])
    q = {}
    for h in HOTELS:
        reported = pnl[h]["EBITDA"]
        a = checks["4c"][h]                       # (a) wrong: invoiced - contract
        total = a + adj["b"][h] + adj["c"][h]
        q[h] = {"reported": reported, "a": a, "b": adj["b"][h], "c": adj["c"][h], "total": total,
                "adjusted": reported + total, "pct": total / reported if reported else 0.0}
    g = {k: sum(q[h][k] for h in HOTELS) for k in ("reported", "a", "b", "c", "total", "adjusted")}
    g["pct"] = g["total"] / g["reported"] if g["reported"] else 0.0
    q["Group"] = g

    nd = {(x["item"], x["hotel"]): float(x["amount_eur"]) for x in inp["net_debt"]}
    loan = nd[("bank_loan", "Group")]
    cash = {h: nd[("cash", h)] for h in HOTELS}
    bonuses = {h: nd[("accrued_bonuses", h)] for h in HOTELS}
    net_debt = loan - sum(cash.values())
    adj_net_debt = net_debt + sum(bonuses.values())

    m = float([x for x in inp["multiple"] if x["item"] == "chosen"][0]["value"])
    refs = [float(x["value"]) for x in inp["multiple"] if x["item"] == "reference"]
    rep = {"ebitda": g["reported"], "mult": m, "ev": g["reported"] * m, "debt": net_debt}
    rep["price"] = rep["ev"] - rep["debt"]
    after = {"ebitda": g["adjusted"], "mult": m, "ev": g["adjusted"] * m, "debt": adj_net_debt}
    after["price"] = after["ev"] - after["debt"]
    return {
        "qoe": q, "loan": loan, "cash": cash, "cash_total": sum(cash.values()), "net_debt": net_debt,
        "bonuses": bonuses, "bonuses_total": sum(bonuses.values()), "adj_net_debt": adj_net_debt,
        "multiple": m, "references": refs, "yield": 1 / m if m else 0.0,
        "reported_view": rep, "after_dd": after,
        "gap": rep["price"] - after["price"], "gap_ebitda": (g["reported"] - g["adjusted"]) * m,
        "gap_debt": adj_net_debt - net_debt,
        "effect": {"a": g["a"] * m, "b": g["b"] * m, "c": g["c"] * m, "bonuses": -sum(bonuses.values())},
        "check7": {h: q[h]["reported"] - pnl[h]["EBITDA"] for h in HOTELS},
        "check8": g["adjusted"] - (pnl["Group"]["EBITDA"] + sum(checks["4c"].values())
                                   + sum(float(a["amount_eur"]) for a in inp["dd_adjustments"])),
    }


# ---------------------------------------------------------------- Step 5
VARIABLE = ["Food and beverage cost", "Sales and marketing"]                    # keep their 2025 share of revenue
FIXED = ["Staff costs", "Utilities and energy", "Repairs and maintenance", "Other operating costs"]  # grow with price
MONEY = ["Rooms revenue", "F&B and other revenue", "Total revenue"] + COST_LINES + [
    "Total operating costs", "GOP (gross operating profit)", "Management fee", "EBITDA"]


def step5_budget(inp, kpis, pnl):
    """2025 actual, the 2026 budget and forecast (same rules, different data), and forecast - budget."""
    a = {(x["case"], x["driver"]): float(x["value"]) for x in inp["assumptions"]}
    terms = {t["term"]: float(t["value"]) for t in inp["contract"]}
    occ25 = {h["hotel"]: float(h["occupancy"]) for h in inp["hotels"]}
    adr25 = {h["hotel"]: float(h["adr_eur"]) for h in inp["hotels"]}

    base = {}
    for h in HOTELS + ["Group"]:
        k, p = kpis[h], pnl[h]
        base[h] = {"Available room-nights": k["Available"], "Sold room-nights": k["Sold"],
                   "Occupancy": occ25[h] if h != "Group" else k["Occupancy"],
                   "ADR (€)": adr25[h] if h != "Group" else k["ADR"],
                   **{m: p["Management fee (as invoiced)"] if m == "Management fee" else p[m] for m in MONEY}}

    def plan(case):
        price, volume = a[(case, "price")], a[(case, "volume")]
        out = {}
        for h in HOTELS:
            b = base[h]
            x = {"Available room-nights": b["Available room-nights"],
                 "Occupancy": b["Occupancy"] * (1 + volume),
                 "ADR (€)": b["ADR (€)"] * (1 + price)}
            x["Sold room-nights"] = x["Available room-nights"] * x["Occupancy"]
            x["Rooms revenue"] = x["Sold room-nights"] * x["ADR (€)"]
            x["F&B and other revenue"] = x["Rooms revenue"] * b["F&B and other revenue"] / b["Rooms revenue"]
            x["Total revenue"] = x["Rooms revenue"] + x["F&B and other revenue"]
            for c in FIXED:
                x[c] = b[c] * (1 + price)
            for c in VARIABLE:
                x[c] = x["Total revenue"] * b[c] / b["Total revenue"]
            x["Total operating costs"] = sum(x[c] for c in COST_LINES)
            x["GOP (gross operating profit)"] = x["Total revenue"] - x["Total operating costs"]
            x["Management fee"] = (terms["base_fee_pct_of_revenue"] * x["Total revenue"]
                                   + terms["incentive_fee_pct_of_gop"] * x["GOP (gross operating profit)"])
            x["EBITDA"] = x["GOP (gross operating profit)"] - x["Management fee"]
            out[h] = x
        g = {key: sum(out[h][key] for h in HOTELS) for key in ["Available room-nights", "Sold room-nights"] + MONEY}
        g["Occupancy"] = g["Sold room-nights"] / g["Available room-nights"]
        g["ADR (€)"] = g["Rooms revenue"] / g["Sold room-nights"]
        out["Group"] = g
        for h in HOTELS + ["Group"]:
            out[h]["Total revenue: change vs 2025"] = out[h]["Total revenue"] / base[h]["Total revenue"] - 1
            out[h]["EBITDA: change vs 2025"] = out[h]["EBITDA"] / base[h]["EBITDA"] - 1
        return out

    bud, fc = plan("budget"), plan("forecast")
    var = {}
    for h in HOTELS + ["Group"]:
        var[h] = {key: fc[h][key] - bud[h][key] for key in base[h]}
    for h in HOTELS:
        var[h]["Volume effect (rooms revenue)"] = (fc[h]["Sold room-nights"] - bud[h]["Sold room-nights"]) * bud[h]["ADR (€)"]
        var[h]["Price effect (rooms revenue)"] = (fc[h]["ADR (€)"] - bud[h]["ADR (€)"]) * fc[h]["Sold room-nights"]
    for key in ("Volume effect (rooms revenue)", "Price effect (rooms revenue)"):
        var["Group"][key] = sum(var[h][key] for h in HOTELS)
    check9 = {h: var[h]["Volume effect (rooms revenue)"] + var[h]["Price effect (rooms revenue)"] - var[h]["Rooms revenue"]
              for h in HOTELS}
    return {"2025": base, "budget": bud, "forecast": fc, "variance": var, "check9": check9}


def run_all(inp):
    """Everything the workbook calculates, from the inputs alone."""
    kpis = step1_kpis(inp)
    pnl, checks = step2_pnl(inp, kpis)
    register, by_hotel, je = step3_assets(inp)
    returns = step3_returns(inp, pnl, by_hotel)
    checks["5"] = {h: by_hotel[h]["Depreciation 2025"] - pnl[h]["Depreciation"] for h in HOTELS}
    checks["6"] = je["debits"] - je["credits"]
    dd = step4_due_diligence(inp, pnl, checks)
    checks["7"], checks["8"] = dd["check7"], dd["check8"]
    budget = step5_budget(inp, kpis, pnl)
    checks["9"] = budget["check9"]
    return {"kpis": kpis, "pnl": pnl, "checks": checks, "register": register, "by_hotel": by_hotel,
            "je": je, "returns": returns, "dd": dd, "budget": budget}


def with_changes(inp, changes):
    """A copy of the inputs with some values changed (used by the change test)."""
    new = copy.deepcopy(inp)
    for table, match, field, value in changes:
        for row in new[table]:
            if all(row[k] == v for k, v in match.items()):
                row[field] = str(value)
    return new


if __name__ == "__main__":
    res = run_all(load_inputs())
    g, r = res["pnl"]["Group"], res["returns"]["Group"]
    print(f"Group 2025: rooms revenue €{res['kpis']['Group']['Rooms revenue']:,.0f}; GOP €{g['GOP (gross operating profit)']:,.0f} "
          f"({g['GOP margin']:.1%}); EBITDA €{g['EBITDA']:,.0f}; EBIT €{g['EBIT']:,.0f}; ROCE {r['ROCE']:.2%}")
    d = res["dd"]
    print(f"Due diligence: adjusted EBITDA €{d['qoe']['Group']['adjusted']:,.0f}; adjusted net debt €{d['adj_net_debt']:,.0f}; "
          f"at {d['multiple']:g}x: enterprise value €{d['after_dd']['ev']:,.0f}, price for the shares €{d['after_dd']['price']:,.0f}")
    b = res["budget"]
    print(f"Budget 2026: revenue €{b['budget']['Group']['Total revenue']:,.0f}, EBITDA €{b['budget']['Group']['EBITDA']:,.0f}; "
          f"forecast EBITDA €{b['forecast']['Group']['EBITDA']:,.0f}; variance €{b['variance']['Group']['EBITDA']:,.0f} "
          f"(rooms revenue: volume €{b['variance']['Group']['Volume effect (rooms revenue)']:,.0f}, "
          f"price €{b['variance']['Group']['Price effect (rooms revenue)']:,.0f})")
