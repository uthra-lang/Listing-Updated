"""GED Listing Output Automation (PUMA).
Install: pip install streamlit pandas openpyxl beautifulsoup4 xlrd
Run:     streamlit run app.py
"""
import html
import io
import re

import pandas as pd
import streamlit as st
from bs4 import BeautifulSoup

# ---------------- SETTINGS (edit here) ----------------
IMAGE_SEP = ","  # separator between several image URLs in one cell
BASE = "https://imageserver.graas.ai/services/uploads/s3/"


def urls(table):
    return {k: f"{BASE}{v}_3dac20_file.jpg" for k, v in table.items()}


GRAAS = urls(dict(
    cap="ng1I/a870", f_men="KoSh/b11b", f_women="oVen/afcd", f_kids="Y0li/b07e",
    f_infant="jZXu/bb5a", m_top="WNB3/bb09", m_btm="nb0K/5d20", w_top="xUqp/5e6b",
    w_skirt="6jmZ/8147", w_dress="VflM/2f24", w_bra="To5A/6620", w_btm="11pvC/26ae",
    b_top="79mF/079b", g_top="DcEq/84c8", k_btm="qicI/b856", infant="FUto/5c84"))
ZALORA = urls(dict(
    cap="wdaq/3eb8", f_men="ZIXR/5e49", f_women="vxxX/cd8f", f_kids="AwPL/cabb",
    f_infant="MvDH/5c6b", m_top="q3aa/5048", m_btm="5CE1/e66d", w_top="sNHX/bdeb",
    w_skirt="Lt07/983b", w_dress="wZ9K/fbfe", w_bra="xzaj/2c01", w_btm="mWch/785f",
    b_top="3HJy/ed02", g_top="3V1A/baac", k_btm="5EkO/0c4c", infant="10LUh/bad3"))
# SOCKS size charts for every marketplace (confirm these, the document conflicts)
SOCKS = {
    "Lazada": urls(dict(m="cN5z/8b9f", w="HkCb/883d")),
    "Shopee": urls(dict(m="HkCb/883d", w="HkCb/883d")),
    "Tiktok": urls(dict(m="cN5z/8b9f", w="HkCb/883d")),
    "Zalora": urls(dict(m="7CmO/34b0", w="RiLN/ca05")),
}
LABELS = dict(
    cap="Cap", f_men="Mens Footwear", f_women="Women Footwear", f_kids="Kids Footwear",
    f_infant="Infaunt Footwear", m_top="Men Tops", m_btm="Mens Btm", w_top="Women Tops",
    w_skirt="Women Skirt", w_dress="Women Dresses", w_bra="Women Bra", w_btm="Womens Btm",
    b_top="Boys Tops", g_top="Girls Tops", k_btm="Kids Clothing", infant="Infant Clothing",
    m_sock="Men socks", w_sock="Womens Socks")


def numbered(prefix, n):
    return [f"{prefix} {i}" for i in range(1, n + 1)]


def split(text):
    return [h.strip() for h in text.split(",")]


SPECS = numbered("Product Specification", 25)
HEADERS = {
    "Lazada": split("Graas SKU,Status,Remarks,Seller SKU,Product Name,Product Name (English),Product Description 1,Product Description 2,Product Description 3,Product Description(English) 1,Product Description(English) 2,Product Description(English) 3,Total variation,Variation 1,Variation 2,Variation 3,Short Description,Product Highlights (English),SRP,Sale Start Date,Sale End Date,RRP,Currency Code,Quantity,Product Image URL(s),Category ID,Tax Class,Brand,Model,Warranty Type,Package Weight (kg),Package Height(cm),Package Length(cm),Package Width(cm),What's in the Box,What's in the Box(English),Size chart Image URL")
    + SPECS + numbered("Template Attribute", 5) + ["Post As Non Variant"],
    "Shopee": split("Graas SKU,Status,Remarks,Seller SKU,Product Name,Product Description 1,Product Description 2,Product Description 3,Total variation,Variation 1,Variation 2,Variation 3,tags,RRP,Currency Code,SRP,Sale Start Date,Sale End Date,Quantity,Product Image URL(s),Category ID,Shipping Service Details,Weight (Kg),Package Length(cm),Package Width(cm),Package Height(cm),Size chart Image URL,Shipping Duration") + SPECS,
    "Tiktok": split("Main Category,Category,Article No,Brand,Product name,Product description,Main image,Image 2,Image 3,Image 4,Image 5,Image 6,Image 7,Product Image 8,Product Image 9,Primary variation name (theme),Primary variation value (option),Primary variation image 1,Secondary variation name (theme),Secondary variation value (option),Parcel weight(g),Parcel length(cm),Parcel width(cm),Parcel height(cm),Retail Price (Local Currency),Quantity,Seller SKU,Size Chart"),
    "Zalora": split("Product Division,ParentSKU,customSKU,itemTitle,itemDescription1,variation1,variation2,itemAmount,noOfItem,imageURI,categoryID,brand,model,browseNodes,Sizesystembrand,Gender,SkuSupplierConfig,ColorFamily,SubcatType,AgeGroup,Size chart"),
}


# ---------------- HELPERS ----------------
def key(value):
    """'Activity Group' -> 'activitygroup' (used for all matching)."""
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def clean(value):
    text = str(value).strip()
    for old, new in (("â„¢", "™"), ("â€™", "'"), ("â€¯", " "), ("&amp;", "&")):
        text = text.replace(old, new)
    return "" if text.lower() in ("nan", "none") else text


def read_sheets(file):
    """Return {sheet name: raw DataFrame of strings, no header}."""
    if file is None:
        return {}
    data = io.BytesIO(file.getvalue())
    if file.name.lower().endswith(".csv"):
        try:
            return {"csv": pd.read_csv(data, header=None, dtype=str, keep_default_na=False, encoding="utf-8-sig")}
        except UnicodeDecodeError:
            data.seek(0)
            return {"csv": pd.read_csv(data, header=None, dtype=str, keep_default_na=False, encoding="cp1252")}
    return pd.read_excel(data, sheet_name=None, header=None, dtype=str, keep_default_na=False)


def records(frame):
    """First row is the header. Returns a list of dicts with normalised keys."""
    if frame is None or frame.empty:
        return []
    heads = [key(h) for h in frame.iloc[0]]
    return [{h: clean(v) for h, v in zip(heads, row)} for row in frame.iloc[1:].values]


def pick_sheet(sheets, *words):
    for word in words:
        for name, frame in sheets.items():
            if key(word) in key(name):
                return frame
    return next(iter(sheets.values()), None)


def price_lookup(sheets, region):
    """PIM Article# -> BAU RRP. Handles title rows and two-level headers."""
    ordered = sorted(sheets.items(), key=lambda s: region.lower() not in s[0].lower())
    for _, frame in ordered:
        for r in range(min(len(frame), 15)):
            heads = [key(v) for v in frame.iloc[r]]
            art = next((i for i, h in enumerate(heads) if "pimarticle" in h), None)
            if art is None:
                continue
            bau = [i for i, h in enumerate(heads) if "bau" in h]
            bau.sort(key=lambda i: "rrp" not in heads[i])
            if not bau and r > 0:
                start = next((i for i, v in enumerate(frame.iloc[r - 1]) if "bau" in key(v)), None)
                if start is not None:
                    bau = [next((i for i in range(start, len(heads)) if "rrp" in heads[i]), start)]
            if bau:
                return {key(row[art]): clean(row[bau[0]]) for row in frame.iloc[r + 1:].values}
    return {}


def image_lookup(sheets):
    """Article Number -> every URL found on that article's row(s)."""
    found = {}
    for row in records(pick_sheet(sheets, "image")):
        article = key(row.get("articlenumber") or row.get("articleno") or row.get("colornumber", ""))
        for value in row.values():
            for url in re.findall(r"https?://[^\s,;|]+", value):
                if article and url not in found.setdefault(article, []):
                    found[article].append(url)
    return found


def find_category(row, table):
    division = key(row.get("productdivision", ""))
    last = "activitygroup" if division == "footwear" else "articlegroup"
    fields = ("productdivision", "agegroup", "gender", "articletype", last)
    for item in table:
        if all(key(item.get(f, "")) == key(row.get(f, "")) for f in fields):
            return item
    return {}


def age_of(row):
    a = key(row.get("agegroup", ""))
    if a in ("adults", "adult", "youthadults", "allages"):
        return "adult"
    if a.startswith("infa"):
        return "infant"
    if a.startswith("preschool"):
        return "preschool"
    return "youth" if a in ("youth", "kids") else ""


# ---------------- SIZE CHART ----------------
def size_chart(mp, row):
    """Return (template label, image URL). Blank when no rule matches."""
    division = key(row.get("productdivision", ""))
    group, kind = key(row.get("articlegroup", "")), key(row.get("articletype", ""))
    gender, age = key(row.get("gender", "")), age_of(row)
    female = gender in ("female", "women", "girls")
    code = None
    # Socks first: they may sit under Accessories OR Apparel
    is_sock = "sock" in group + kind + key(row.get("regionaldisplayname", ""))
    if is_sock and division != "footwear":
        if age == "adult" and gender:
            side = "w" if female else "m"
            return "sizechart=" + LABELS[side + "_sock"], SOCKS[mp][side]
        if not (age == "infant" and division == "apparel"):
            return "", ""
    if division == "accessories":
        allowed = ("unisex", "male", "youth", "preschool", "infants")
        if group == "headwear" and age in ("adult", "youth", "preschool") and gender in allowed:
            code = "cap"
    elif division == "footwear":
        if age == "adult":
            code = "f_women" if female else "f_men" if gender in ("male", "unisex") else None
        elif age:
            code = "f_infant" if age == "infant" else "f_kids"
    elif division == "apparel":
        tops = group in ("tops", "jackets", "performancetees", "polos", "layering", "suits")
        bottoms = group in ("bottoms", "shorts", "pants")
        skirts = group in ("skirtsdresses", "skirts", "dresses")
        if age == "infant":
            code = "infant"
        elif age == "adult" and female:
            if skirts:
                code = "w_dress" if "dress" in kind or group == "dresses" else "w_skirt"
            else:
                code = "w_top" if tops else "w_btm" if bottoms else "w_bra" if group == "underwear" else None
        elif age == "adult" and gender in ("male", "unisex"):
            code = "m_top" if tops else "m_btm" if bottoms else None
        elif age in ("youth", "preschool"):
            if group == "suits" and mp in ("Lazada", "Shopee"):
                code = "k_btm"
            elif tops:
                code = "g_top" if female else "b_top"
            elif bottoms or (female and skirts):
                code = "k_btm"
    if not code:
        return "", ""
    table = ZALORA if mp == "Zalora" else GRAAS
    return "sizechart=" + LABELS[code], table[code]


# ---------------- NAME, SIZE, DESCRIPTION ----------------
def colour_of(row):
    return re.sub(r"\d+", "", row.get("searchcolorname", "")).strip(" -_/")


def product_name(mp, row):
    name = row.get("regionaldisplayname", "")
    for pattern, new in ((r"\bSlide Sandals\b", "Sports Sandals"),
                         (r"\bSlides\b(?! Slippers)", "Slides Slippers"),
                         (r"\bTrainers\b", "Shoes"), (r"\bLicence\b", "PUMA"), (r"\bReplica\b", "")):
        name = re.sub(pattern, new, name, flags=re.I)
    collab = bool(re.search(r"\bPUMA x\b|\bx PUMA\b", name, re.I))
    unisex = bool(re.search(r"\bUnisex\b", name, re.I))
    name = re.sub(r"\bUnisex\b", "", name, flags=re.I)
    if not collab:
        name = re.sub(r"\bPUMA\b", "", name, flags=re.I)
    elif mp == "Zalora":
        name = re.sub(r"\bPUMA x\b|\bx PUMA\b", "", name, flags=re.I)
    name = " ".join(name.split())
    gender, age = key(row.get("gender", "")), age_of(row)
    if not re.search(r"\b(Men|Men's|Women|Women's|Boy's|Girl's|Boys|Girls)\b", name, re.I):
        if age == "adult":
            name += {"female": " Women", "male": " Men"}.get(gender, "")
        elif age:
            word = {"female": "Girl's", "male": "Boy's"}.get(gender, "")
            words = name.split()
            if word and len(words) > 1 and words[-1].lower() in ("youth", "kids"):
                words.insert(-2, word)  # e.g. Graphic Boy's Tee Youth
            elif word:
                words.append(word)
            name = " ".join(words)
        unisex = unisex or (gender == "unisex" and bool(age))
    if mp == "Zalora":
        unisex = unisex or (collab and gender not in ("male", "female"))
        name = f"Unisex {name}" if unisex else name
    else:
        if collab:
            name = f"[NEW] {name}" + (" Unisex" if unisex else "")
        else:
            name = "[NEW] PUMA " + ("Unisex " if unisex else "") + name
    colour = colour_of(row)
    if colour and f"({colour.lower()})" not in name.lower():
        name += f" ({colour})"
    return " ".join(name.split())


def malay_suffix(row):
    division = key(row.get("productdivision", ""))
    group, kind = key(row.get("articlegroup", "")), key(row.get("articletype", ""))
    gender, age = key(row.get("gender", "")), age_of(row)
    who = {"unisex": "Uniseks", "male": "Lelaki", "female": "Wanita"}.get(gender, "")
    if not age:
        return ""
    if age != "adult":
        who = "Remaja" if age == "youth" and division == "apparel" else "Kanak-kanak"
    noun = ""
    if division == "accessories":
        nouns = dict(headwear="Topi", bags="Beg", balls="Bola", gloves="Sarung Tangan",
                     sportbands="Aksesori Kepala", waterbottles="Botol", socks="Stokin")
        noun = nouns.get(group, "")
    elif division == "footwear":
        noun = "Selipar" if re.search("sandal|slide", kind) else "Kasut"
    elif division == "apparel":
        rules = (("sock", "Stokin"), ("underwear", "Baju Dalam"), ("skirt", "Kain"),
                 ("jacket|layering", "Jaket"), ("short(?!sleeve)", "Seluar Pendek"),
                 ("bottom|pant", "Seluar"), ("top|tee|shirt|polo|dress|suit", "Baju"))
        for text in (kind, group):
            noun = noun or next((n for p, n in rules if re.search(p, text)), "")
    return f"{noun} {who}" if noun and who else ""


def size_value(mp, region, row):
    size = row.get("sizeuk", "")
    if not size:
        return ""
    if mp == "Zalora":
        table = {"adult": "One Size", "youth": "M", "kids": "S", "ua": "S", "osfa": "One Size", "2xl": "XXL"}
        table.update({f"{n}xl": "X" * n + "L" for n in range(3, 8)})
        return table.get(size.lower(), size)
    table = {"osfa": "One size", "mini": "XS", "kids": "S", "youth": "M", "adult": "L", "ua": "S"}
    size = table.get(size.lower(), size)
    size = re.sub(r"(?<=\d)\s*Y\b", "yrs", size, flags=re.I)
    if key(row.get("productdivision", "")) == "footwear":
        return ("US:" if mp == "Lazada" and region == "PH" else "UK:") + size
    is_sock = "sock" in key(row.get("regionaldisplayname", "") + row.get("articlegroup", ""))
    if mp == "Tiktok" and not is_sock and re.fullmatch(r"\d+(\.\d+)?", size):
        return "UK:" + size
    return "Int:" + size


def size_order(row):
    size = row.get("sizeuk", "").lower()
    order = ["xxs", "xs", "s", "m", "l", "xl", "xxl", "3xl", "4xl", "5xl", "6xl", "7xl", "osfa"]
    alias = {"mini": "xs", "kids": "s", "ua": "s", "youth": "m", "adult": "l", "2xl": "xxl"}
    size = alias.get(size, size)
    if size in order:
        return (1, order.index(size), size)
    number = re.match(r"\d+(\.\d+)?", size)
    return (0, float(number.group()), size) if number else (2, 0, size)


JUNK = (r"Learn more\s*(at|:)?\s*(https?://)?(www\.|about\.)?"
        r"(puma\.com/forever-?better|bettercotton\.org/massbalance)/?\.?"
        r"|(https?://)?www\.leatherworkinggroup\.com/?\.?")


def sections(raw):
    """Split LongDescription into story / features / details."""
    if "&lt;" in raw:
        raw = html.unescape(raw)
    soup = BeautifulSoup(raw, "html.parser")
    for tag in soup(["br", "p", "li", "ul", "div", "h1", "h2", "h3", "h4", "h5", "h6"]):
        tag.insert_before("\n")
        tag.insert_after("\n")
    result = {"story": [], "features": [], "details": []}
    current = "story"
    for line in soup.get_text().split("\n"):
        line = " ".join(re.sub(JUNK, "", line, flags=re.I).split()).strip(" •-–—")
        heading = re.fullmatch(r"(product story|features\s*(&|\+|and)\s*benefits|details)\s*:?", line, re.I)
        if heading:
            first = heading.group(1).lower()[0]
            current = {"p": "story", "f": "features", "d": "details"}[first]
        elif line:
            result[current].append(line)
    return result


def description(mp, row):
    part = sections(row.get("longdescription", ""))
    details = part["details"][:]
    if mp in ("Shopee", "Tiktok") and row.get("styleno"):
        details.append(f"Style : {row['styleno']}")
    blocks = ["\n".join(part["story"])]
    for title, items in (("FEATURES & BENEFITS", part["features"]), ("DETAILS", details)):
        if items:
            blocks.append("\n".join([title] + [f"- {i}" for i in items]))
    if mp == "Tiktok":
        blocks.insert(0, "PUMA memastikan anda sentiasa selangkah di hadapan dengan teknologi inovatif "
                         "yang diterapkan dalam reka bentuk kasut dan pakaian kami.")
    return "\n\n".join(b for b in blocks if b)


def short_description(row):
    fields = split("Brand,Color Name,Gender,Activity Group,Collection,Material,Material Local,Upper Material,Mid Sole Material,Outer Sole Material,Shell Material,Toe Type,Heel Type,Fastener,Fit,PUMA Technology,Technology Purpose,Style Number")
    source = {"Color Name": colour_of(row), "Upper Material": row.get("upper", ""),
              "Mid Sole Material": row.get("midsole", ""), "Outer Sole Material": row.get("outersole", ""),
              "Shell Material": row.get("shell", ""), "Style Number": row.get("styleno", "")}
    items = [f"<li>{f} : {source.get(f, row.get(key(f), ''))}</li>" for f in fields]
    return re.sub("Licence", "PUMA", "\n".join(["<ul>"] + items + ["</ul>"]), flags=re.I)


def main_category(row):
    division = key(row.get("productdivision", ""))
    group, kind = key(row.get("articlegroup", "")), key(row.get("articletype", ""))
    gender, age = key(row.get("gender", "")), age_of(row)
    if age in ("youth", "preschool", "infant"):
        return "Kids' Fashion"
    if age != "adult":
        return ""
    wear = {"male": "Menswear & Underwear", "female": "Womenswear & Underwear"}
    if division == "footwear":
        return "Shoes"
    if division == "apparel":
        return wear.get(gender, "")
    if group == "socks":
        return wear["female"] if gender == "female" else wear["male"]
    if group == "bags":
        return "Luggage & Bags"
    if group in ("gloves", "balls", "waterbottles") or (group == "sportbands" and "hair" not in kind):
        return "Sports & Outdoor"
    return "Accessories" if group in ("headwear", "belts", "scarves", "sportbands") else ""


# ---------------- BUILD OUTPUT ----------------
def category_specs(item):
    values = []
    for head, cell in item.items():
        if head.startswith("itemspec"):
            values += [v.strip() for v in re.split(r"[\n|;]", cell) if v.strip()]
    return values


def build(mp, region, input_file, tracker_file, category_file, image_file):
    sheets = read_sheets(input_file)
    rows = records(pick_sheet(sheets, "input"))
    if not rows or not {"colornumber", "ean"} <= set(rows[0]):
        raise ValueError("The Input sheet needs ColorNumber and EAN columns in its first row.")
    groups, seen = {}, set()
    for number, row in enumerate(rows, start=2):
        row["colornumber"] = row["colornumber"].strip()
        row["ean"] = re.sub(r"\.0$", "", row["ean"])
        if not row["colornumber"] and not row["ean"]:
            continue
        if not row["colornumber"] or not row["ean"]:
            raise ValueError(f"Input row {number}: ColorNumber or EAN is blank.")
        if "E+" in row["ean"].upper():
            raise ValueError(f"Input row {number}: EAN is in scientific notation. Format the column as text/number.")
        if row["ean"] not in seen:
            seen.add(row["ean"])
            groups.setdefault(row["colornumber"], []).append(row)

    prices = price_lookup(read_sheets(tracker_file), region)
    cat_sheets = read_sheets(category_file)
    categories = records(pick_sheet(cat_sheets, mp, "category"))
    nodes = records(next((f for n, f in cat_sheets.items() if "browsenode" in key(n)), None))
    subcats = {key(n.get("category", "")): n.get("subcattype", "") for n in nodes}
    images = image_lookup(read_sheets(image_file))
    currency = {"PH": "PHP", "SG": "SGD", "MY": "MYR"}[region]
    output, notes = [], []

    for article, members in groups.items():
        members.sort(key=size_order)
        pictures = images.get(key(article), [])
        price = prices.get(key(article), "")
        entries = [(members[0], True)] if mp in ("Lazada", "Shopee") else []
        entries += [(m, False) for m in members]
        for row, parent in entries:
            sku = article if parent else row["ean"]
            item = find_category(row, categories)
            label, chart = size_chart(mp, row)
            name = product_name(mp, row)
            colour = row.get("colorname", "")
            size = size_value(mp, region, row)
            cat_id = item.get("categoryid", "")
            if mp == "Lazada":
                story = " ".join(sections(row.get("longdescription", ""))["story"])
                out = {
                    "Seller SKU": sku, "Product Name": name,
                    "Product Description 1": "userTemplate-PumaAccessories",
                    "Short Description": short_description(row), "RRP": price,
                    "Currency Code": currency, "Quantity": 0,
                    "Product Image URL(s)": IMAGE_SEP.join(pictures), "Category ID": cat_id,
                    "Tax Class": "default", "Brand": "PUMA", "Model": article,
                    "Warranty Type": "No Warranty", "Package Weight (kg)": 0.5,
                    "Package Height(cm)": 15, "Package Length(cm)": 12, "Package Width(cm)": 12,
                    "What's in the Box": f"1 X {name}", "Size chart Image URL": chart,
                    "Template Attribute 1": label,
                    "Template Attribute 2": f"description={story}" if story else "",
                    "Template Attribute 3": f"productstory=<h3>Product Story</h3><p>{story}</p>" if story else "",
                }
                if parent:
                    out["Total variation"] = len(members)
                    out.update({f"Product Specification {i}": v
                                for i, v in zip(range(3, 11), category_specs(item))})
                else:
                    out.update({"Variation 1": colour, "Variation 2": size,
                                "Product Specification 1": f'sku.color_family=["{colour}"]',
                                "Product Specification 2": f'sku.size=["{size}"]'})
            elif mp == "Shopee":
                shipping = "Standard Local:40.00" if region == "PH" else "Doorstep Delivery:1.75"
                out = {
                    "Seller SKU": sku, "Product Name": name, "RRP": price,
                    "Currency Code": currency, "Quantity": 0,
                    "Product Image URL(s)": IMAGE_SEP.join(pictures), "Category ID": cat_id,
                    "Shipping Service Details": shipping, "Weight (Kg)": 0.5,
                    "Package Length(cm)": 12, "Package Width(cm)": 12, "Package Height(cm)": 15,
                    "Size chart Image URL": chart,
                }
                if parent:
                    out["Product Description 1"] = description(mp, row)
                    out["Total variation"] = len(members)
                    out.update({f"Product Specification {i}": v
                                for i, v in zip(range(1, 11), category_specs(item))})
                else:
                    out.update({"Variation 1": colour, "Variation 2": size})
            elif mp == "Tiktok":
                suffix = malay_suffix(row)
                out = {
                    "Main Category": main_category(row), "Category": item.get("category", ""),
                    "Article No": article, "Brand": "PUMA",
                    "Product name": f"{name}, {suffix}" if suffix else name,
                    "Product description": description(mp, row),
                    "Primary variation name (theme)": "Color", "Primary variation value (option)": colour,
                    "Secondary variation name (theme)": "Size", "Secondary variation value (option)": size,
                    "Parcel weight(g)": 500, "Parcel length(cm)": 12, "Parcel width(cm)": 12,
                    "Parcel height(cm)": 15, "Retail Price (Local Currency)": price,
                    "Quantity": 0, "Seller SKU": sku, "Size Chart": chart,
                }
                out.update(dict(zip(HEADERS[mp][6:15], pictures)))  # Main image .. Product Image 9
            else:  # Zalora
                age, gender = age_of(row), row.get("gender", "")
                young = age in ("youth", "preschool", "infant")
                if young:
                    gender = {"male": "Boys", "female": "Girls", "unisex": "Unisex-kids"}.get(key(gender), gender)
                ages = {"infant": "(0-2 yrs) - Baby",
                        "preschool": "(3-7 yrs) - Kids" if region == "PH" else "(03-07 yrs) - Kids",
                        "youth": "(8-12 yrs) - Junior" if region == "PH" else "(08-12 yrs) - Junior"}
                if young and key(row.get("productdivision", "")) == "apparel":
                    system = "EU"
                else:
                    system = "UK" if re.match(r"\d+(\.\d+)?($|-)", size) else "International" if size else ""
                family = re.sub(r"\bgray\b", "grey", colour_of(row).lower()).replace("metallic", "silver")
                out = {
                    "Product Division": row.get("productdivision", ""), "ParentSKU": members[0]["ean"],
                    "customSKU": sku, "itemTitle": name, "itemDescription1": description(mp, row),
                    "variation1": colour, "variation2": size, "itemAmount": price, "noOfItem": 0,
                    "imageURI": IMAGE_SEP.join(pictures), "categoryID": cat_id, "brand": "PUMA",
                    "model": row.get("styleno", ""), "browseNodes": item.get("browsenodes", ""),
                    "Sizesystembrand": system, "Gender": gender, "SkuSupplierConfig": article,
                    "ColorFamily": family, "SubcatType": subcats.get(key(item.get("category", "")), ""),
                    "AgeGroup": ages.get(age, ""), "Size chart": chart,
                }
            output.append(out)
            if not parent:
                missing = [text for text, bad in (
                    ("size chart", not chart), ("category", category_file and not item),
                    ("price", tracker_file and not price), ("image", image_file and not pictures)) if bad]
                if missing:
                    notes.append({"ColorNumber": article, "EAN": row["ean"], "Left blank": ", ".join(missing)})

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        pd.DataFrame(output, columns=HEADERS[mp]).to_excel(writer, index=False, sheet_name="Output")
    filename = f"TiktokMY_Output.xlsx" if mp == "Tiktok" else f"{mp} {region}_Output.xlsx"
    return buffer.getvalue(), filename, notes, len(seen)


# ---------------- USER INTERFACE ----------------
def main():
    st.set_page_config(page_title="GED Listing Output Automation", layout="wide")
    state = st.session_state
    state.setdefault("mp", None)
    files = dict.fromkeys(["Input", "Ecom Tracker", "Category", "Image"])
    with st.sidebar:
        st.title("GED Listing Output Automation")
        region = st.selectbox("Select region", ["SG", "MY", "PH"], index=None)
        if region != "MY" and state.mp == "Tiktok":
            state.mp = None
        st.subheader("Marketplace")
        for market in ["Lazada", "Shopee", "Zalora"] + (["Tiktok"] if region == "MY" else []):
            st.button(market, use_container_width=True, on_click=state.update, kwargs={"mp": market},
                      type="primary" if state.mp == market else "secondary")
        if state.mp:
            st.subheader("File Uploads")
            for label in files:
                need = "Mandatory" if label == "Input" else "Optional"
                files[label] = st.file_uploader(f"{label} ({need})", type=["xlsx", "xls", "csv"], key=label)

    st.header("PUMA Listing Automation")
    st.write(f"**Region:** {region or 'Not selected'}  |  **Marketplace:** {state.mp or 'Not selected'}")
    signature = (region, state.mp, tuple(f.file_id if f else None for f in files.values()))
    if state.get("signature") != signature:  # any change hides the old download
        state.signature = signature
        state.pop("result", None)

    if st.button("Run", type="primary"):
        state.pop("result", None)
        if not region:
            st.warning("Please select a region.")
        elif not state.mp:
            st.warning("Please select a marketplace.")
        elif not files["Input"]:
            st.warning("Please upload the Input file.")
        else:
            try:
                with st.spinner("Generating output..."):
                    state.result = build(state.mp, region, *files.values())
            except Exception as error:
                st.error(f"The output could not be generated: {error}")

    if "result" in state:
        data, filename, notes, count = state.result
        st.success(f"Output generated successfully: {count} EANs.")
        if notes:
            with st.expander(f"Review: {len(notes)} SKUs have blank mapped fields"):
                st.dataframe(pd.DataFrame(notes), hide_index=True)
        _, middle, _ = st.columns([1, 1, 1])
        middle.download_button("Download", data, filename, use_container_width=True,
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    main()
