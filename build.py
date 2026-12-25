"""Search data: medicines, marketing authorisation holders and manufacturers.
python3 build.py [cache]   writes site/data/*.json and state.json.gz. cache = folder that keeps downloads, for repeated runs.
state.json.gz (or seed.json.gz) holds the last good copy of every source: one that fails or shrinks sharply keeps its older data and prints FAILED.
Backbone: EMA Article 57 list (all EEA countries). National registers add authorisation numbers; Latvia and Croatia add manufacturers.
Needs openpyxl, python-calamine, scan.py, translate.py, names.txt, words.txt."""
import collections, gzip, concurrent.futures as cf, csv, datetime, functools, hashlib, html, http.cookiejar, io, json, math, re, sys, urllib.parse, urllib.request, zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from python_calamine import CalamineWorkbook
ARGS = sys.argv[1:]; sys.argv[1:] = []
import scan as S, translate as T
CACHE = Path(ARGS[0]) if ARGS else None
OUT = Path(__file__).parent / "site" / "data"
LEGAL = S.LEGAL
S.ALIAS.update(reddys="reddy", watson="teva", hospira="pfizer", genentech="roche")
CODES = {"Austria": "AT", "Belgium": "BE", "Bulgaria": "BG", "Croatia": "HR", "Cyprus": "CY", "Czech Republic": "CZ", "Denmark": "DK", "Estonia": "EE", "Finland": "FI", "France": "FR", "Germany": "DE",
 "Greece": "GR", "Hungary": "HU", "Iceland": "IS", "Ireland": "IE", "Italy": "IT", "Latvia": "LV", "Liechtenstein": "LI", "Lithuania": "LT", "Luxembourg": "LU", "Malta": "MT", "Netherlands": "NL", "Norway": "NO",
 "Poland": "PL", "Portugal": "PT", "Romania": "RO", "Slovakia": "SK", "Slovenia": "SI", "Spain": "ES", "Sweden": "SE", "United Kingdom (Northern Ireland)": "XI", "European Union": "EU"}


def get(url, data=None, headers={}, opener=None):
    if CACHE is None or opener: return S.get(url, data, headers, opener)
    f = CACHE / hashlib.md5((url + str(data)).encode()).hexdigest()
    if not f.exists(): f.write_bytes(S.get(url, data, headers))
    return f.read_bytes()


# ---- names
@functools.lru_cache(None)
def brand_key(name):
    """Brand without strength, form, accents and local spelling (Pantoprazol = Pantoprazole)."""
    words = re.findall(r"[a-z0-9]+", T.plain(S.base(name)))
    return " ".join(T.skeleton(w) or w for w in words)


SALT = set("""hydrochloride dihydrochloride monohydrochloride hydrochlorid hemihydrate monohydrate dihydrate trihydrate tetrahydrate pentahydrate hexahydrate heptahydrate sesquihydrate hydrate anhydrous base maleate mesilate mesylate dimesilate
 besilate besylate tosilate tartrate bitartrate hydrogentartrate citrate dihydrogen fumarate hemifumarate hydrogen succinate hemisuccinate sodium disodium trisodium potassium dipotassium calcium magnesium phosphate acetate sulfate sulphate bisulfate hydrogensulfate
 hydrobromide bromide nitrate chloride pamoate embonate esilate edisilate malate oxalate lactate gluconate propionate dipropionate valerate furoate proxetil axetil medoxomil disoproxil etexilate cilexetil arginine lysine erbumine tromethamine trometamol
 meglumine micronised micronized granules amorphous solvate hemitartrate dihydrogenphosphate as of for the ph eur pheur bp usp jp d l dl lysinate isobutanolammonium iminobis ethanolamine diolamine olamine tert-butylamine butylamine calcium-dihydrate edisylate methylsulfate metilsulfate napsylate tosylate mesylates palmitate saccharate cypionate cipionate""".split())
MINERAL = set("sodium potassium calcium magnesium aluminium zinc ferrous ferric iron lithium silver barium copper ammonium manganese strontium selenium dimethyl monomethyl monoethyl bismuth cobalt chromium hydrogen benzoyl lauryl".split())


SAME = dict(x.split("=") for x in """acetaminophen=paracetamol aspirin=acetylsalicylic-acid albuterol=salbutamol levalbuterol=levosalbutamol meperidine=pethidine glyburide=glibenclamide rifampin=rifampicin cyclosporine=ciclosporin cromolyn=cromoglicic-acid
 mesalamine=mesalazine methimazole=thiamazole leucovorin=folinic-acid levoleucovorin=levofolinic-acid torsemide=torasemide isoproterenol=isoprenaline dextroamphetamine=dexamfetamine amphetamine=amfetamine hydroxyurea=hydroxycarbamide divalproex=valproic-acid valproate=valproic-acid
 nitroglycerin=glyceryl-trinitrate glycopyrrolate=glycopyrronium succinylcholine=suxamethonium phytonadione=phytomenadione dicyclomine=dicycloverine benztropine=benzatropine colecalciferol=cholecalciferol chlorpheniramine=chlorphenamine
 bupropion=bupropion estrogens=estrogens norepinephrine=norepinephrine noradrenaline=norepinephrine adrenaline=epinephrine lignocaine=lidocaine frusemide=furosemide busulphan=busulfan norethindrone=norethisterone niacin=nicotinic-acid ursodiol=ursodeoxycholic-acid meclizine=meclozine sulfisoxazole=sulfafurazole metaproterenol=orciprenaline propoxyphene=dextropropoxyphene proparacaine=proxymetacaine cephradine=cefradine thiothixene=tiotixene macrogols=macrogol""".split())
US = {"ethinyl estradiol": "Ethinylestradiol", "polyethylene glycol": "Macrogol", "macrogol": "Macrogol", "glyceryl trinitrate": "Glyceryl trinitrate", "sterile water": "Water for injection", "water for injection": "Water for injection", "penicillin g": "Benzylpenicillin", "penicillin v": "Phenoxymethylpenicillin", "clavulanate": "Clavulanic acid", "alendronate": "Alendronic acid", "ibandronate": "Ibandronic acid", "risedronate": "Risedronic acid", "mycophenolate": "Mycophenolic acid", "aminosalicylate": "Aminosalicylic acid"}


@functools.lru_cache(None)
def ingredient(part):
    text = re.sub(r"\(.*?\)", " ", part).strip()
    text = re.sub(r"^(\w+(?:mab|cept|stim|alfa|ase|tide|kin|glargine|aspart|lispro))-[a-z]{4}$", r"\1", text, flags=re.I)
    for k, v in US.items():
        if re.match(k + r"\b", text, re.I): return v
    first = re.match(r"\w+", text); alias = SAME.get(first[0].lower()) if first else None
    if alias and all(T.plain(w) in SALT for w in re.findall(r"[^\W\d_]+", text[first.end():])): return (alias.replace("-", " ") if "-" in alias else T.drug(alias) or alias).capitalize()
    words = re.findall(r"[^\W\d_][\w-]*", text)
    if not words: return re.sub(r"\s+", " ", part).strip().capitalize()
    low = [T.plain(w) for w in words]; core = list(dict.fromkeys(w for w, l in zip(words, low) if l not in SALT))
    if not core or low[0] in MINERAL: return re.sub(r"\s+", " ", text).capitalize()
    if len(core) == 2 and T.plain(core[1]) == "acid": core = core[:1] if T.drug(core[0]) else core
    if len(core) == 1:
        d = T.drug(core[0])
        if d: return d[0].upper() + d[1:]
    return " ".join(core).capitalize()


@functools.lru_cache(None)
def drug_key(text):
    parts = [ingredient(p) for t in text.split("|") for p in re.split(r",\s+(?![^(]*\))", t) if p.strip()]
    parts = sorted(dict.fromkeys(p for p in parts if p))
    return " + ".join(parts[:6]) + (f" + {len(parts) - 6} more" if len(parts) > 6 else "")


ROUTES = [("Eye, ear and nose", r"ocular|ophthalm|conjunct|intravitre|auric|nasal|intracamer"), ("Inhalation", r"inhal|pulmon|tracheo"),
 ("Vaginal and rectal", r"vagin|rectal|uterin|cervic"), ("Patches", r"transdermal"), ("Injection and infusion", r"intra(?!uter|vag|cerv)|subcut|epidural|periart|perineur|infiltr|dialys|infus|inject|extracorp|parent|haemofil|implant|epilesion"),
 ("Oral", r"oral|gastro|sublingual|buccal|oromuc|dental|gingiv|oroph|enteral"), ("Skin", r"cutan|topic|scalp|skin")]
ROUTES = [(n, re.compile(p)) for n, p in ROUTES]
def route(text):
    t = text.lower()
    hits = [n for n, p in ROUTES if p.search(t)]
    return hits[0] if hits else "Other"


HOMEO = re.compile(r"\b[DCK]\d{1,4}\b|\bD\d+\b|homeopath|homöopath", re.I)


def tidy(name):
    n = re.sub(r"\s*\(Art\.? ?57\)", "", re.sub(r"\s+", " ", name)).strip(" ,;")
    n = re.sub(r"\b(Gmbh|Kgaa|Ag|Bv|Sa|Sas|Srl|Spa|Ab|Oy|Kg|Plc|Nv|Ehf|Sl|Slu|Se|Oü|Uab|Sia|Zrt|Kft|Aps|Sarl|Sro|Lda|Hf|Ltda)\b\.?(?=$|[\s,.&])", lambda m: {"Gmbh": "GmbH", "Kgaa": "KGaA", "Aps": "ApS", "Bv": "B.V.", "Plc": "Plc", "Srl": "S.r.l.", "Spa": "S.p.A.", "Oy": "Oy", "Sro": "s.r.o.", "Zrt": "Zrt.", "Kft": "Kft.", "Ehf": "ehf", "Hf": "hf", "Lda": "Lda.", "Ltda": "Ltda."}.get(m[1], m[1].upper()), n)
    return re.sub(r"\b(Llc|Usa|Uk|Us)\b", lambda m: m[1].upper(), n)


# ---- sources
def article57():
    page = "https://www.ema.europa.eu/en/documents/other/article-57-product-data_en.xlsx"
    rows = CalamineWorkbook.from_filelike(io.BytesIO(get(page))).get_sheet_by_index(0).to_python()
    top = next(i for i, r in enumerate(rows) if str(r[0]).startswith("Product name"))
    asof = re.search(r"(\d\d)/(\d\d)/(\d{4})", str(rows[0][0]))
    out = [[re.sub(r"\s+", " ", str(c)).strip() for c in r[:5]] for r in rows[top + 1:] if r[0] and r[4]]
    if len(out) < 100000: raise ValueError("incomplete")
    return out, f"{asof[3]}-{asof[2]}-{asof[1]}" if asof else ""


# National registers: list of (country code, brand, holder, number, link id, [manufacturers])
def latvia():
    z = zipfile.ZipFile(io.BytesIO(get("https://dati.zva.gov.lv/zalu-registrs/export/HumanProducts.xml.zip"))); out = {}
    for p in ET.parse(z.open(z.namelist()[0])).getroot().find("products"):
        d = {c.tag: (c.text or "").strip() for c in p}
        if d["status"] != "1" or d["prd_removed"] != "0" or d["parallel_importer"] or d["authorisation_procedure"].startswith("Paral"): continue
        eu = d["authorisation_procedure"].startswith("Eiropas"); no = re.sub(r"(EU/1/\d+/\d+).*", r"\1", d["authorisation_no"])
        mk = [makers_lv(m) for m in d["manufacturer"].split(";") if m.strip()]
        k = ("EU" if eu else "LV", no); o = out.setdefault(k, (k[0], d["short_name"] or d["original_name"], re.sub(r",[^,]*$", "", d["marketing_authorisation_holder"]), no, "" if eu else no, [], "LV"))
        o[5].extend(m for m in mk if m not in o[5])
    return list(out.values())


def makers_lv(t):
    name, _, land = t.strip().rpartition(",")
    return (name.strip(), "", land.strip()) if name else (land.strip(), "", "")


HRLAND = {"Hrvatska": "Croatia", "Njemačka": "Germany", "Austrija": "Austria", "Slovenija": "Slovenia", "Mađarska": "Hungary", "Italija": "Italy", "Francuska": "France", "Španjolska": "Spain", "Švedska": "Sweden", "Danska": "Denmark", "Irska": "Ireland", "Nizozemska": "Netherlands",
 "Belgija": "Belgium", "Poljska": "Poland", "Češka": "Czech Republic", "Češka Republika": "Czech Republic", "Republika Češka": "Czech Republic", "Slovačka": "Slovakia", "Grčka": "Greece", "Portugal": "Portugal", "Rumunjska": "Romania", "Bugarska": "Bulgaria", "Malta": "Malta", "Cipar": "Cyprus", "Finska": "Finland",
 "Island": "Iceland", "Norveška": "Norway", "Litva": "Lithuania", "Latvija": "Latvia", "Estonija": "Estonia", "Velika Britanija": "United Kingdom", "Ujedinjeno Kraljevstvo": "United Kingdom", "Ujedinjena Kraljevina": "United Kingdom", "Švicarska": "Switzerland", "Srbija": "Serbia", "Luksemburg": "Luxembourg",
 "Bosna i Hercegovina": "Bosnia and Herzegovina", "Sjeverna Makedonija": "North Macedonia", "Makedonija": "North Macedonia", "Sjedinjene Američke Države": "United States", "SAD": "United States", "Indija": "India", "Turska": "Türkiye", "Kina": "China", "Izrael": "Israel", "Lihtenštajn": "Liechtenstein"}
def croatia():
    t = get("https://www.halmed.hr/en/lijekovi/Baza-lijekova", b"status_lijeka=85&trazi_baza=OK").decode("utf-8", "replace")
    rows = S.xlsx(get("https://www.halmed.hr" + re.search(r"/en/Download/xls/lijekovi/[^\"]+", t)[0])); top = next(i for i, r in enumerate(rows) if r[0] == "Name"); out = []
    for r in rows[top + 1:]:
        if not r[0] or not str(r[2] or "").startswith("HR-H"): continue
        mk = []
        for m in re.split(r"<br\s*/?>|\n", r[7] or ""):
            w = [html.unescape(x).strip() for x in m.split(",") if x.strip()]
            if not w: continue
            land = HRLAND.get(w[-1], ""); w = w[:-1] if land else w
            n = 2 if len(w) > 1 and T.plain(w[1]).replace(".", "").replace(" ", "") in LEGAL else 1
            mk.append((", ".join(w[:n]), w[-1] if len(w) > n else "", land))
        out.append(("HR", r[0], (r[8] or "").split(",")[0], r[2], "", list(dict.fromkeys(mk)), "HR"))
    return out


def estonia():
    o = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar())); u = "https://www.ravimiregister.ee/en/default.aspx?pv=Andmed.Ravimid"
    c = CACHE and CACHE / "estonia"
    if c and c.exists(): raw = c.read_bytes()
    else:
        t = S.get(u, opener=o).decode(); f = {}
        for m in re.finditer(r'<input[^>]*type="hidden"[^>]*>', t):
            n, v = re.search(r'name="([^"]+)"', m[0]), re.search(r'value="([^"]*)"', m[0])
            if n: f[n[1]] = html.unescape(v[1]) if v else ""
        raw = S.get(u, urllib.parse.urlencode({**f, "ctl04$bttnHumRavimid.x": 5, "ctl04$bttnHumRavimid.y": 5}).encode(), opener=o)
        if c: c.write_bytes(raw)
    out = []
    for r in csv.DictReader(io.StringIO(raw.decode("utf-8-sig")), delimiter=";"):
        no = (r["Marketing authorization number"] or "").strip(); eu = no.startswith("EU/")
        if no: out.append(("EU" if eu else "EE", r["Name"], r["Marketing autorization holder or manufacturer"], re.sub(r"(EU/1/\d+/\d+).*", r"\1", no), "", [], "EE"))
    return out


def france():
    raw = get("https://base-donnees-publique.medicaments.gouv.fr/download/file/CIS_bdpm.txt")
    try: t = raw.decode("utf-8")
    except UnicodeDecodeError: t = raw.decode("cp1252", "replace")
    rows = [l.split("\t") for l in t.splitlines() if l.strip()]
    return [("FR", r[1], r[10].strip().split(";")[0], r[0], r[0], [], "FR") for r in rows if len(r) > 10 and r[4] == "Autorisation active" and r[5] in ("Procédure nationale", "Procédure décentralisée", "Procédure de reconnaissance mutuelle")]


def spain():
    def page(n): return json.loads(get(f"https://cima.aemps.es/cima/rest/medicamentos?autorizados=1&pagina={n}"))
    first = page(1); pages = math.ceil(first["totalFilas"] / first["tamanioPagina"])
    with cf.ThreadPoolExecutor(6) as ex: rows = first["resultados"] + [r for p in ex.map(page, range(2, pages + 1)) for r in p["resultados"]]
    if len(rows) < first["totalFilas"] * .98: raise ValueError("incomplete")
    return [("ES", r["nombre"], r["labtitular"], r["nregistro"], r["nregistro"], [], "ES") for r in rows if not r.get("ema") and re.fullmatch(r"\d{4,6}", r["nregistro"])]


def italy():
    rows = csv.DictReader(io.StringIO(get("https://drive.aifa.gov.it/farmaci/confezioni_fornitura.csv").decode("utf-8-sig", "replace")), delimiter=";"); out = {}
    for r in rows:
        if r["STATO_AMMINISTRATIVO"] == "Autorizzata" and r["TIPO_PROCEDURA"].startswith("Procedura") and "Central" not in r["TIPO_PROCEDURA"]:
            out.setdefault(r["COD_FARMACO"], ("IT", r["DENOMINAZIONE"], r["RAGIONE_SOCIALE"], r["COD_FARMACO"], "", [], "IT"))
    return list(out.values())


def czechia():
    B = "https://opendata.sukl.gov.cz/soubory/NKOD/DLP/nkod_dlp_"; tab = lambda n: csv.DictReader(io.StringIO(get(B + n + ".csv").decode("utf-8-sig")))
    org = {(r["ZKR_ORG"], r["ZEM"]): r["NAZEV"] for r in tab("organizace")}; out = {}
    for r in tab("lecivepripravky"):
        if r["REG"] == "R" and not r["SDOV"] and r["REG_PROC"] != "EUR": out.setdefault(r["RC"], ("CZ", r["NAZEV"], org.get((r["DRZ"], r["ZEMDRZ"]), r["DRZ"]), r["RC"], r["KOD_SUKL"], [], "CZ"))
    return list(out.values())


def ema_pages():
    d = json.loads(get("https://www.ema.europa.eu/en/documents/report/medicines-output-medicines_json-report_en.json"))["data"]
    return {brand_key(x["name_of_medicine"]): x["medicine_url"].rsplit("/", 1)[-1] for x in d if x["category"] == "Human" and x["medicine_status"] == "Authorised"}


def maker_key(m):
    w = [x for x in re.findall(r"[a-z0-9]+", T.plain(m[0].split(",")[0]).replace(".", "").replace("&", " ")) if x not in LEGAL]
    return (" ".join(w) or T.plain(m[0])) + "|" + m[2]


def main():
    OUT.mkdir(parents=True, exist_ok=True); today = datetime.date.today().isoformat()
    import world as W
    HERE = Path(__file__).parent; old = {}
    for f in ("state.json.gz", "seed.json.gz"):
        if (HERE / f).exists(): old = json.loads(gzip.decompress((HERE / f).read_bytes())); break
    REG = dict(LV=latvia, HR=croatia, EE=estonia, FR=france, ES=spain, IT=italy, CZ=czechia)
    JOBS = dict(EMA=article57, PAGES=ema_pages, US=lambda: W.load(get), SUPPLIERS=lambda: W.suppliers(get), **REG); state, failed = {}, []
    size = lambda c, d: len(d[0]) if c == "EMA" else len(d)
    with cf.ThreadPoolExecutor(10) as ex:
        run = {c: ex.submit(f) for c, f in JOBS.items()}
        for c, f in run.items():
            try:
                d = f.result(); least = size(c, old[c]["data"]) * .7 if c in old else 500
                if size(c, d) < least: raise ValueError(f"only {size(c, d)} entries")
                state[c] = dict(date=today, data=d); print(c, size(c, d))
            except Exception as x:
                print("FAILED", c, repr(x)[:200])
                if c not in old: raise SystemExit(f"no earlier copy of {c}")
                state[c] = old[c]; failed.append(c)
    (HERE / "state.json.gz").write_bytes(gzip.compress(json.dumps(state, ensure_ascii=False, separators=(",", ":")).encode(), 9, mtime=0))
    (rows, asof), pages, abroad, supply = (state[c]["data"] for c in ("EMA", "PAGES", "US", "SUPPLIERS"))
    nat = [n for c in REG for n in state[c]["data"]]
    # index of the national entries
    comp = functools.lru_cache(None)(S.company)
    exact, loose = collections.defaultdict(list), collections.defaultdict(list)
    for n in nat:
        b = brand_key(n[1]); exact[(n[0], b, comp(n[2]))].append(n); loose[(n[0], b)].append(n)
    maker = {}; names = collections.defaultdict(collections.Counter)
    def mid(m):
        k = maker_key(m); names[k][(tidy(m[0]), m[1], m[2])] += 1; return k
    # brand + company -> manufacturers, from the Latvian and Croatian registers
    made = collections.defaultdict(dict)
    for n in nat:
        for m in n[5]: made[(brand_key(n[1]), "EU" if n[0] == "EU" else comp(n[2]))].setdefault(mid(m), n[6])
    G = collections.OrderedDict(); used = set(); hit = collections.Counter(); tot = collections.Counter()
    for name, sub, rt, land, holder in rows:
        code = CODES.get(land)
        if not code: print("unknown country", land); continue
        co = comp(holder); b = brand_key(name); cat = route(rt); d = drug_key(sub)
        g = G.setdefault((d, b, co, cat), dict(names=collections.Counter(), sub=collections.Counter(), at=collections.OrderedDict(), route=collections.Counter()))
        g["names"][name] += 1; g["sub"][sub] += 1; g["route"][rt] += 1; e = g["at"].setdefault((code, tidy(holder)), {})
        tot[code] += 1; found = exact.get((code, b, co)) or []
        if not found:
            l = loose.get((code, b), []); found = l if len({comp(n[2]) for n in l}) == 1 else []
        if found: hit[code] += 1
        for n in found: e[n[3]] = n[4]; used.add(id(n))
    for code, name, sub, rt, holder, no, link in abroad:
        co = comp(holder); b = brand_key(name); d = drug_key(sub); cat = route(rt)
        g = G.setdefault((d, b, co, cat), dict(names=collections.Counter(), sub=collections.Counter(), at=collections.OrderedDict(), route=collections.Counter()))
        g["names"][name] += 1; g["sub"][sub] += 1; g["route"][rt] += 1; g["at"].setdefault((code, tidy(holder)), {})[no] = link; tot[code] += 1
    for c in sorted(tot): print(c, tot[c], "entries,", f"{hit[c] / tot[c]:.0%} with number")
    H, M, C, D = {}, {}, {}, {}; idx = lambda t, k: t.setdefault(k, len(t)); items = []; port = collections.Counter()
    for (d, b, co, cat), g in G.items(): port[co] += len({k[0] for k in g["at"]})
    for (d, b, co, cat), g in G.items():
        mk = dict(g.get("mk", {})); eu = any(k[0] == "EU" for k in g["at"])
        mk.update(made.get((b, "EU"), {}) if eu else made.get((b, co), {}) if any(k[0] != "US" for k in g["at"]) else {})
        at = [[c, idx(H, h), *([[[n, l] if l and l != n else n for n, l in list(e.items())[:60]]] if e else [])] for (c, h), e in g["at"].items()]
        sub = g["sub"].most_common(1)[0][0]; full = sub if T.plain(sub) != T.plain(d) else ""
        items.append([g["names"].most_common(1)[0][0], idx(D, d), idx(C, co), cat, at, [[idx(M, k), s] for k, s in mk.items()], full[:300], 1 if HOMEO.search(sub) else 0, pages.get(b, "") if eu else ""])
    order = sorted(range(len(items)), key=lambda i: (-len({a[0] for a in items[i][4]}), items[i][0].lower())); items = [items[i] for i in order]
    label = lambda k: names[k].most_common(1)[0][0]
    # one readable name per company group: its most frequent holder name
    cn = collections.defaultdict(collections.Counter); hl = list(H)
    for x in items:
        for a in x[4]: cn[x[2]][hl[a[1]]] += 1
    up = {k: k.upper() for k in "msd gsk ucb csl eg abc gl".split()} | {"gl pharma": "G.L. Pharma", "b. braun": "B. Braun", "bbraun": "B. Braun", "orion": "Orion", "johnson": "Johnson & Johnson (Janssen)", "sun": "Sun Pharma", "leo pharma": "LEO Pharma", "reddy": "Dr. Reddy's", "merck": "Merck (Germany)", "abbvie": "AbbVie", "glaxosmithkline": "GSK", "astrazeneca": "AstraZeneca"}
    # groups with several legal entities get a short name, others the name of their only holder
    cl = list(C); cls = [[up.get(k, k.title()) if len(cn[i]) > 3 else cn[i].most_common(1)[0][0], port[k], S.group(k, port[k])] for i, k in enumerate(cl)]
    ml = [[label(k)[0], label(k)[1], label(k)[2]] for k in M]
    lands = {v: k.replace("United Kingdom (Northern Ireland)", "UK (Northern Ireland)").replace("European Union", "EU-wide (central)").replace("Czech Republic", "Czechia") for k, v in CODES.items()}
    lands.update(W.LANDS)
    api = collections.defaultdict(dict)
    for sub, co in supply:
        i = D.get(drug_key(sub))
        if i is not None: api[i].setdefault(re.sub(r"[^a-z0-9]", "", co.lower()), co)
    api = {i: sorted(v.values(), key=str.lower) for i, v in api.items()}; print(len(api), "drugs with ingredient suppliers,", len({c for v in api.values() for c in v}), "suppliers")
    n = collections.Counter(c for x in items for c in {a[0] for a in x[4]})
    head = dict(built=today, asof=asof, older={c: state[c]["date"] for c in failed}, entries=len(rows) + len(abroad), lands={c: [lands[c], n[c]] for c in sorted(n, key=lambda c: (c != "EU", lands[c]))}, holders=hl, companies=cls, makers=ml, drugs=list(D), api=api, world=[c for c in W.LANDS if n[c]])
    (OUT / "index.json").write_text(json.dumps(head, ensure_ascii=False, separators=(",", ":")), "utf8")
    (OUT / "items.json").write_text("[\n" + ",\n".join(json.dumps(x, ensure_ascii=False, separators=(",", ":")) for x in items) + "\n]", "utf8")
    print(len(items), "products", len(D), "ingredients", len(hl), "holders", len(cl), "company groups", len(ml), "manufacturers;", sum(bool(x[5]) for x in items), "products with manufacturer")
    un = [x for x in nat if id(x) not in used]; print("national entries not matched:", collections.Counter(x[0] for x in un))
    return items, head, un


if __name__ == "__main__": main()
