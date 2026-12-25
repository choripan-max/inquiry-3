"""Countries outside Europe. United States: Drugs@FDA approvals, and active ingredient suppliers from the FDA's drug listing (NDC)."""
import collections, io, json, re, zipfile
LANDS = {"US": "United States"}
def table(get, name):
    z = zipfile.ZipFile(io.BytesIO(get(f"https://download.open.fda.gov/drug/{name}-0001-of-0001.json.zip")))
    return json.load(z.open(z.namelist()[0]))["results"]


def load(get):
    out = []
    for a in table(get, "drugsfda/drug-drugsfda"):
        m = re.fullmatch(r"(NDA|ANDA|BLA)(\d+)", a["application_number"])
        by = collections.OrderedDict()
        for p in a.get("products", []) if m else []:
            if p.get("marketing_status") in ("Prescription", "Over-the-counter", "Discontinued") and p.get("active_ingredients"):
                by.setdefault(((p.get("brand_name") or ""), ", ".join((i.get("name") or "") for i in p["active_ingredients"]), (p.get("route") or "")), []).append(p["marketing_status"])
        for (brand, sub, rt), st in by.items():
            no = f"{m[1]} {m[2]}" + (" (discontinued)" if all(s == "Discontinued" for s in st) else "")
            out.append(("US", brand.title(), sub.title(), rt.lower().title(), (a.get("sponsor_name") or "Not stated").title(), no, m[2]))
    if len(out) < 15000: raise ValueError("FDA list incomplete")
    return out


def suppliers(get):
    """(active ingredient, company) pairs from the FDA's listing of bulk ingredients for human medicines."""
    return sorted({(", ".join(i["name"].title() for i in r["active_ingredients"]), r["labeler_name"].strip()) for r in table(get, "ndc/drug-ndc")
                   if r.get("marketing_category") == "BULK INGREDIENT" and r.get("active_ingredients") and r.get("labeler_name")})
