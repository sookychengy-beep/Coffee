"""Scrape NZ coffee roasters' Shopify stores into coffees.json.
Run monthly (see .github/workflows/monthly.yml below). Needs: pip install requests
Add roasters to ROASTERS; check each one exposes /products.json (most Shopify stores do).
"""
import json, re, time, datetime, requests

ROASTERS = [  # name, base URL. Main block: your nz_coffee_roasters.xlsx. `python scrape_coffees.py --check` shows which serve /products.json
    ("East Coast Roast Coffee", "https://eastcoastroast.co.nz"),
    ("Max Coffee", "https://maxcoffee.co.nz"),
    ("Sabio Coffee", "https://sabiocoffee.co.nz"),
    ("Turning Point Coffee", "https://turningpointcoffee.co.nz"),
    ("3 Beans Coffee Roasters", "https://www.3beans.co.nz"),
    ("Allies Coffee", "https://www.allies.co.nz"),
    ("Allpress Espresso", "https://allpress.com"),
    ("Altezano Brothers", "https://altezanobrothers.co.nz"),
    ("Altura Coffee", "https://www.alturacoffee.co.nz"),
    ("Anastasis Coffee Roasters", "https://www.anastasiscoffee.com"),
    ("Aotea Roast Co.", "https://www.aotearoast.co.nz"),
    ("Atomic Coffee Roasters", "https://atomiccoffee.co.nz"),
    ("Be Specialty Coffee Roasters", "https://www.bespecialty.co.nz"),
    ("Brightside Coffee Roasters", "https://brightsidecoffee.co.nz"),
    ("Cascade Coffee Co.", "https://www.cascadecoffee.co.nz"),
    ("Chiasso Coffee Roasters", "https://chiasso.co.nz"),
    ("Deadly Sin Coffee Co.", "https://deadlysincoffee.co.nz"),
    ("Dear Deer Coffee Roasting Bar", "https://deardeercoffee.co.nz"),
    ("Eighthirty Coffee Roasters", "https://eighthirty.com"),
    ("Espresso Workshop Coffee Roasters", "https://www.espressoworkshop.co.nz"),
    ("FRED Coffee", "https://fredcoffee.com"),
    ("Handpicked Coffee Roasters", "https://handpickedcoffeenz.com"),
    ("Ignite Coffee", "https://www.ignitecoffee.co.nz"),
    ("Jack's Coffee", "https://jackscoffee.co.nz"),
    ("Karajoz Coffee Company", "https://www.karajoz.co.nz"),
    ("Kōkako Organic Coffee", "https://www.kokako.co.nz"),
    ("Local Hero Coffee Works", "https://localherocoffeeworks.com"),
    ("Matakana Coffee Roasters", "https://www.matakanacoffee.co.nz"),
    ("Miller's Coffee", "https://millerscoffee.co.nz"),
    ("Mt Atkinson Coffee", "https://mtatkinson.co.nz"),
    ("Red Rabbit Coffee Co.", "https://redrabbitcoffee.co.nz"),
    ("Seven Hills Roasters", "https://sevenhills.co.nz"),  # site blocked automated checks; may block scraping too
    ("Society Coffee Roasters", "https://www.societycoffee.co.nz"),
    ("The Coffee Store", "https://thecoffeestore.co.nz"),
    ("The New Zealand Coffee Co.", "https://www.thenzcoffeeco.co.nz"),
    ("Toasted Coffee Roasters", "https://toasted.co.nz"),
    ("Vibe Coffee Roasters", "https://vibecoffee.co.nz"),
    ("Wētā Coffee", "https://wetacoffee.co.nz"),
    ("Coffee Lala", "https://www.coffeelala.com"),
    ("Essenza Coffee Company", "https://essenzacoffee.co.nz"),
    ("Grey Roasting Co.", "https://greyroastingco.com"),
    ("Laroma Coffee Company", "https://laroma.co.nz"),
    ("Raglan Roast", "https://raglanroast.co.nz"),
    ("Red Cherry Roasters", "https://www.redcherryroasters.co.nz"),
    ("Rocket Coffee Roasters", "https://rocketcoffee.co.nz"),
    ("SL.OW Coffee Roasters", "https://slowcoffee.co.nz"),  # site blocked automated checks; may block scraping too
    ("Bay Coffee Company", "https://www.baycoffee.co.nz"),
    ("Excelso Coffee", "https://excelso.co.nz"),
    ("Fixation Coffee", "https://fixationcoffee.co.nz"),
    ("Folk Coffee Roasters", "https://folkcoffee.nz"),
    ("Fusion Coffee", "https://www.fusioncoffee.co.nz"),
    ("Little Drum Coffee", "https://littledrumcoffee.co.nz"),
    ("Nitrous Coffee", "https://www.nitrouscoffee.co.nz"),
    ("Empire Coffee Roasters", "https://www.empirecoffeeroasters.co.nz"),
    ("Firsthand Coffee", "https://firsthand.coffee"),
    ("Hawthorne Coffee Roasters", "https://hawthornecoffee.co.nz"),
    ("Switch Coffee Roasters", "https://switchcoffee.co.nz"),
    ("Thirdeye Coffee Roasters", "https://thirdeyecoffee.nz"),
    ("Devils Cup Coffee", "https://devilscup.co.nz"),
    ("Escape Coffee Roasting Co.", "https://escapecoffee.nz"),
    ("IncaFé Organic Coffee", "https://www.incafe.co.nz"),
    ("Ozone Coffee Roasters", "https://ozonecoffee.co.nz"),
    ("Proof & Stock Coffee", "https://proofandstock.com"),  # site blocked automated checks; may block scraping too
    ("Arrosta Coffee Roasting Co.", "https://arrostacoffee.co.nz"),
    ("Ebony Coffee Roasters", "https://ebonycoffee.co.nz"),
    ("Havoc Coffee", "https://havoccoffee.co.nz"),
    ("Mouthwater Coffee Company", "https://www.mouthwater.co.nz"),
    ("Wild Side Coffee Roasters", "https://wildsidecoffee.co.nz"),
    ("Acme Coffee", "https://www.acmeandco.co.nz"),
    ("Coffee Supreme", "https://coffeesupreme.com"),
    ("Dark Horse Coffee Co.", "https://darkhorsecoffee.co.nz"),
    ("Elemental Coffee", "https://elementalcoffee.co.nz"),
    ("Flight Coffee", "https://flightcoffee.co.nz"),
    ("Frank's Coffee", "https://frankscoffee.nz"),
    ("Good Fortune Coffee Co.", "https://goodfortunecoffee.co.nz"),
    ("Gumboot Coffee", "https://gumbootcoffee.co.nz"),
    ("Havana Coffee Works", "https://havana.co.nz"),  # site blocked automated checks; may block scraping too
    ("Karamu Coffee", "https://karamucoffee.co.nz"),
    ("L'affare", "https://laffare.co.nz"),
    ("Martinborough Coffee Company", "https://martinboroughcoffeecompany.co.nz"),
    ("Mojo Coffee", "https://mojo.coffee"),
    ("People's Coffee", "https://peoplescoffee.co.nz"),  # site blocked automated checks; may block scraping too
    ("Rich Coffee Roasters", "https://richcoffee.co.nz"),
    ("Ripe Coffee", "https://ripecoffee.co.nz"),
    ("Roasted Addiqtion Coffee Roasters", "https://roastedaddiqtion.co.nz"),
    ("The Roastery", "https://www.theroastery.nz"),
    ("Rabbit Island Coffee Co.", "https://rabbitislandcoffee.co.nz"),
    ("Tonic Coffee Roasters", "https://www.toniccoffeeroasters.co.nz"),
    ("Kush Coffee", "https://www.kush.co.nz"),
    ("Pomeroy's Coffee and Tea Co.", "https://www.pomeroys.co.nz"),
    ("Sublime Coffee Roasters", "https://www.sublimecoffeeroasters.co.nz"),
    ("CPR Coffee Co.", "https://www.cprcoffee.co.nz"),  # site blocked automated checks; may block scraping too
    ("Ritual Coffee Company", "https://www.ritualcoffee.co.nz"),
    ("Addington Coffee Co-op", "https://www.addingtoncoffee.org.nz"),
    ("Black & White Coffee Cartel", "https://www.blackandwhitecoffee.co.nz"),
    ("C4 Coffee Co.", "https://c4coffee.co"),
    ("Coffee Embassy", "https://www.coffeeembassy.co.nz"),
    ("Coffee Worx", "https://coffeeworx.co.nz"),  # site blocked automated checks; may block scraping too
    ("Hummingbird Coffee", "https://www.hummingbirdcoffee.com"),
    ("Prima Roastery", "https://primaroastery.co.nz"),
    ("Switch Espresso", "https://www.switchespresso.co.nz"),  # site blocked automated checks; may block scraping too
    ("The Fairlie Good Store", "https://fairliegood.store"),
    ("Three Llamas Gourmet Coffee", "https://www.threellamascoffee.com"),
    ("Underground Coffee Roasters", "https://undergroundcoffee.co.nz"),
    ("Unknown Chapter Coffee Roasters", "https://www.unknownchaptercoffee.co.nz"),
    ("Viking Coffee Roasters", "https://vikingcoffee.co.nz"),
    ("Vivace Espresso", "https://vivaceespresso.co.nz"),
    ("Black Lab Coffee Roasters", "https://blacklabcoffee.co.nz"),
    ("Common Ground Espresso", "https://commongroundespresso.co.nz"),
    ("Epic Coffee", "https://epiccoffee.co.nz"),
    ("Ffocee Coffee Roasters", "https://www.ffocee.com"),  # site blocked automated checks; may block scraping too
    ("Koffie Wanaka", "https://www.koffie.co.nz"),
    ("Patagonia Chocolates", "https://www.patagoniachocolates.co.nz"),  # site blocked automated checks; may block scraping too
    ("Ryder Specialty Coffee", "https://ryderspecialtycoffee.com"),
    ("Strictly Coffee Roasters", "https://strictlycoffee.co.nz"),
    ("Vanguard Specialty Coffee Co.", "https://vanguardcoffee.co.nz"),
    ("Wolf Coffee Roasters", "https://wolfcoffee.co.nz"),
    ("Mint Roastery", "https://mintroastery.co.nz"),
    # Extra roasters from web lists, URLs unverified:
    ("Manuka Brothers", "https://www.manukabrothers.co.nz"),
    ("Jailbreaker", "https://www.jailbreakercoffee.co.nz"),
    ("Lyttelton Coffee Company", "https://www.lytteltoncoffeecompany.co.nz"),
    ("Mackenzie", "https://www.mackenziecoffee.co.nz"),
    ("ROAR", "https://www.roarcoffee.co.nz"),
    ("Robert Harris", "https://www.robertharris.co.nz"),
    ("Jed's", "https://www.jedscoffee.co.nz"),
    ("Waiheke Island Coffee Roasting", "https://www.waihekecoffee.co.nz"),
]

FLAVOURS = ["chocolate", "caramel", "nutty", "hazelnut", "almond", "berry", "blueberry",
    "strawberry", "citrus", "orange", "lemon", "stone fruit", "peach", "apricot", "floral",
    "jasmine", "honey", "toffee", "vanilla", "cherry", "apple", "tropical", "spice",
    "brown sugar", "cocoa", "red wine", "tea"]
BREW = {"espresso": ["espresso"], "filter": ["filter", "pour over", "v60", "batch brew"],
        "plunger": ["plunger", "french press", "immersion"], "aeropress": ["aeropress"],
        "stovetop": ["stovetop", "moka"]}
ROAST = {"light": ["light roast", "light-medium", "filter roast", "omni"],
         "medium": ["medium roast", "medium"], "dark": ["dark roast", "dark"]}
# Non-coffee products: checked against title + product type
BAD = re.compile(r"\b(capsules?|pods?|nespresso|nespresso-compatible|machines?|grinders?|kettles?|brewers?|drippers?|chemex|scales?|tampers?|"
    r"filter papers?|paper filters?|mugs?|keepcups?|tumblers?|gift|vouchers?|subscriptions?|merch|tees?|t-shirts?|hoodies?|apparel|"
    r"tea|chai|chocolates?|milk|syrups?|cleaners?|descal\w*|tablets?|accessor\w*|equipment|instant|sachets?|bundle kit|books?)\b", re.I)
# Strong signals from tags only
BAD_TAGS = re.compile(r"capsule|pod|machine|equipment|merch|accessor|gift", re.I)

def strip(html): return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", html or "")).strip()

def tag_all(text, table):
    t = text.lower()
    return [k for k, words in table.items() if any(w in t for w in words)]

def parse(roaster, base, p):
    title, body = p["title"], strip(p.get("body_html"))
    tags = " ".join(p.get("tags") or [])
    blob = f"{title} {tags} {body}".lower()
    ptype = (p.get("product_type") or "")
    if BAD.search(f"{title} {ptype}") or BAD_TAGS.search(tags + " " + ptype): return None
    # real coffee is sold by weight (250g, 1kg...) -- machines and capsules aren't
    has_weight = any(re.search(r"\b\d+(\.\d+)?\s?(g|gm|kg)\b", f"{title} {v.get('title') or ''} {v.get('option1') or ''}".lower())
                     for v in p["variants"])
    if not has_weight: return None
    m = re.search(r"(?:tasting )?notes?\s*[:\-]\s*([^.|]{5,120})", body, re.I)
    notes = [f for f in FLAVOURS if f in (m.group(1).lower() if m else blob)]
    prices = [float(v["price"]) for v in p["variants"] if v.get("price")]
    return {"roaster": roaster, "name": title, "url": f"{base}/products/{p['handle']}",
        "image": (p["images"][0]["src"] if p.get("images") else None),
        "price_from": min(prices) if prices else None,
        "available": any(v.get("available") for v in p["variants"]),
        "brew": tag_all(f"{title} {tags} {body[:400]}", BREW),
        "roast": (tag_all(f"{title} {tags} {body[:400]}", ROAST) or [None])[0],
        "notes": notes, "origin": (m and m.group(1)[:80]) or ""}

def check():
    for name, base in ROASTERS:
        try:
            r = requests.get(f"{base}/products.json", params={"limit": 1}, timeout=15,
                             headers={"User-Agent": "nz-coffee-index/1.0"})
            ok = r.ok and "products" in r.json()
        except Exception: ok = False
        print(("OK   " if ok else "FAIL ") + name, base)

def main():
    out = []
    for name, base in ROASTERS:
        page = 1
        while True:
            try:
                r = requests.get(f"{base}/products.json", params={"limit": 250, "page": page},
                                 headers={"User-Agent": "nz-coffee-index/1.0"}, timeout=30)
                r.raise_for_status()
                prods = r.json().get("products", [])
            except Exception as e:
                print(f"! {name}: {e}"); break
            if not prods: break
            out += [c for p in prods if (c := parse(name, base, p))]
            page += 1; time.sleep(1.5)  # be polite
        print(name, "done")
    json.dump({"updated": datetime.date.today().isoformat(), "coffees": out},
              open("coffees.json", "w"), indent=1)
    print(len(out), "coffees")

if __name__ == "__main__":
    import sys
    check() if "--check" in sys.argv else main()

# --- .github/workflows/monthly.yml ---
# on: {schedule: [{cron: "0 3 1 * *"}], workflow_dispatch: {}}
# jobs: {scrape: {runs-on: ubuntu-latest, permissions: {contents: write}, steps: [
#   {uses: actions/checkout@v4}, {uses: actions/setup-python@v5, with: {python-version: "3.12"}},
#   {run: "pip install requests && python scrape_coffees.py"},
#   {run: "git config user.name bot && git config user.email bot@x && git add coffees.json && git commit -m monthly -a || true && git push"}]}}
