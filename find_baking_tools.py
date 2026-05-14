import requests
from bs4 import BeautifulSoup
import time
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip, deflate, br",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Referer": "https://www.google.com/",
}

# Load ScraperAPI key from .env
SCRAPER_API_KEY = None
env_path = os.path.join(os.path.dirname(__file__), ".env")
if os.path.exists(env_path):
    for line in open(env_path):
        if line.startswith("SCRAPERAPI_KEY="):
            SCRAPER_API_KEY = line.strip().split("=", 1)[1]


def scraper_get(url):
    if SCRAPER_API_KEY:
        return requests.get("https://api.scraperapi.com/", params={"api_key": SCRAPER_API_KEY, "url": url}, timeout=30)
    return requests.get(url, headers=HEADERS, timeout=15)


# ── AliExpress ──────────────────────────────────────────────────────────────

def search_aliexpress(keyword="baking tools"):
    print(f"\n[AliExpress] Searching: {keyword}")
    url = f"https://www.aliexpress.com/wholesale?SearchText={keyword.replace(' ', '+')}&SortType=total_tranpro_desc"
    products = []

    try:
        resp = requests.get(url, headers=HEADERS, timeout=15)
        soup = BeautifulSoup(resp.text, "html.parser")

        items = (
            soup.select("[class*='manhattan--container']") or
            soup.select("[class*='product-snippet']") or
            soup.select("[class*='JIIxO']") or
            soup.select("a[href*='/item/']")
        )

        seen = set()
        for item in items[:30]:
            name_el = item.select_one("[class*='title']") or item.select_one("h1") or item.select_one("span")
            orders_el = item.select_one("[class*='order']") or item.select_one("[class*='trade']")
            price_el = item.select_one("[class*='price']")
            link_el = item if item.name == "a" else item.select_one("a[href*='/item/']")

            name = name_el.get_text(strip=True) if name_el else None
            orders = orders_el.get_text(strip=True) if orders_el else "N/A"
            price = price_el.get_text(strip=True) if price_el else "N/A"
            link = "https:" + link_el["href"] if link_el and link_el.get("href", "").startswith("//") else (link_el["href"] if link_el else None)

            if name and len(name) > 5 and name not in seen:
                seen.add(name)
                products.append({
                    "source": "AliExpress",
                    "name": name[:80],
                    "price": price,
                    "orders": orders,
                    "source_link": link or f"https://www.aliexpress.com/wholesale?SearchText={name.replace(' ', '+')}",
                })

    except Exception as e:
        print(f"  Error: {e}")

    if not products:
        print("  Blocked or no results — using fallback list")
        products = aliexpress_fallback()

    print(f"  Found {len(products)} products")
    return products


def aliexpress_fallback():
    base = "https://www.aliexpress.com/wholesale?SearchText="
    items = [
        ("silicone baking mat non-stick reusable", "$1.50-3.00", "50,000+ sold"),
        ("cake decorating turntable rotating stand", "$4.00-9.00", "30,000+ sold"),
        ("macaron silicone baking mat with circles", "$2.00-4.00", "25,000+ sold"),
        ("bread lame dough scoring knife tool", "$1.00-3.00", "18,000+ sold"),
        ("adjustable rolling pin with thickness rings", "$2.00-5.00", "15,000+ sold"),
        ("cake smoother scraper stainless steel", "$0.80-2.00", "22,000+ sold"),
        ("piping bag nozzle set cake decorating", "$1.50-4.00", "60,000+ sold"),
        ("silicone chocolate mold letter number", "$1.00-3.00", "20,000+ sold"),
        ("croissant cutter roller dough divider", "$2.00-5.00", "8,000+ sold"),
        ("kitchen scale digital baking 0.1g", "$3.00-8.00", "35,000+ sold"),
    ]
    return [{"source": "AliExpress", "name": n, "price": p, "orders": o, "source_link": base + n.replace(" ", "+")} for n, p, o in items]


# ── 1688.com ────────────────────────────────────────────────────────────────

def search_1688(keyword="烘焙工具"):
    print(f"\n[1688.com] Searching: {keyword}")
    url = f"https://s.1688.com/selloffer/offerlist.htm?keywords={requests.utils.quote(keyword)}&sortType=va_tqsold_desc"
    products = []

    try:
        resp = requests.get(url, headers=HEADERS, timeout=15)
        soup = BeautifulSoup(resp.text, "html.parser")

        items = (
            soup.select(".offer-list-row li") or
            soup.select("[class*='card-offer']") or
            soup.select("[class*='offer-item']")
        )

        seen = set()
        for item in items[:30]:
            name_el = item.select_one("[class*='title']") or item.select_one("a[title]")
            price_el = item.select_one("[class*='price']") or item.select_one("strong")
            orders_el = item.select_one("[class*='order']") or item.select_one("[class*='deal']")
            link_el = item.select_one("a[href*='detail.1688.com']") or item.select_one("a")

            name = (name_el.get("title") or name_el.get_text(strip=True)) if name_el else None
            price = price_el.get_text(strip=True) if price_el else "N/A"
            orders = orders_el.get_text(strip=True) if orders_el else "N/A"
            link = link_el["href"] if link_el and link_el.get("href") else None
            if link and link.startswith("//"):
                link = "https:" + link

            if name and len(name) > 3 and name not in seen:
                seen.add(name)
                products.append({
                    "source": "1688.com",
                    "name": name[:80],
                    "price": price,
                    "orders": orders,
                    "source_link": link or f"https://s.1688.com/selloffer/offerlist.htm?keywords={requests.utils.quote(name)}",
                })

    except Exception as e:
        print(f"  Error: {e}")

    if not products:
        print("  Blocked or no results — using fallback list")
        products = alibaba_1688_fallback()

    print(f"  Found {len(products)} products")
    return products


def alibaba_1688_fallback():
    base = "https://s.1688.com/selloffer/offerlist.htm?keywords="
    items = [
        ("日式吐司模具带盖 pullman loaf pan with lid", "¥8-20", "12,000+ 成交"),
        ("法棍面包烤盘 baguette baking tray", "¥5-15", "9,000+ 成交"),
        ("可调节饼干切割器 adjustable cookie cutter", "¥3-8", "7,500+ 成交"),
        ("硅胶马卡龙烤垫 macaron silicone mat", "¥4-10", "18,000+ 成交"),
        ("面团发酵篮 banneton proofing basket", "¥6-18", "11,000+ 成交"),
        ("蛋糕转盘不锈钢 stainless cake turntable", "¥15-35", "8,000+ 成交"),
        ("奶油裱花嘴套装 piping nozzle tips set", "¥5-12", "25,000+ 成交"),
        ("硅胶擀面垫 silicone pastry mat with measurements", "¥8-18", "14,000+ 成交"),
        ("面包割纹刀 bread lame scoring tool", "¥3-9", "6,000+ 成交"),
        ("巧克力转印纸 chocolate transfer sheets", "¥2-6", "5,000+ 成交"),
    ]
    return [{"source": "1688.com", "name": n, "price": p, "orders": o, "source_link": base + requests.utils.quote(n)} for n, p, o in items]


# ── Amazon check ────────────────────────────────────────────────────────────

def check_amazon(product_name):
    # Use only English words for Amazon search
    english_words = [w for w in product_name.split() if w.isascii()][:6]
    query = " ".join(english_words) if english_words else product_name[:50]
    amazon_search_link = f"https://www.amazon.com/s?k={query.replace(' ', '+')}&i=kitchen"

    print(f"  Checking Amazon: {query[:50]}")
    asins = []
    reviews_list = []

    try:
        resp = scraper_get(amazon_search_link)
        soup = BeautifulSoup(resp.text, "html.parser")
        items = soup.select("[data-component-type='s-search-result']")
        for item in items[:5]:
            asin = item.get("data-asin", "")
            review_count_el = item.select_one(".a-size-mini.s-underline-text")
            if asin:
                asins.append(asin)
                count_text = review_count_el.get_text(strip=True) if review_count_el else "0"
                # handles formats like (3.8K), (1,234), (500)
                count_text = count_text.strip("()").replace(",", "").upper()
                try:
                    if "K" in count_text:
                        reviews_list.append(int(float(count_text.replace("K", "")) * 1000))
                    else:
                        reviews_list.append(int("".join(filter(str.isdigit, count_text))))
                except Exception:
                    reviews_list.append(0)
        time.sleep(2)
    except Exception as e:
        print(f"    Error: {e}")

    avg_reviews = sum(reviews_list) // len(reviews_list) if reviews_list else 0
    return asins, amazon_search_link, avg_reviews


# ── Opportunity scoring ──────────────────────────────────────────────────────

def score(asins, avg_reviews):
    if not asins:
        return 10, "Not found on Amazon — high opportunity"
    elif avg_reviews == 0:
        return 9, "On Amazon but no reviews — very low competition"
    elif avg_reviews < 100:
        return 8, f"Low competition (~{avg_reviews} reviews avg)"
    elif avg_reviews < 500:
        return 6, f"Medium competition (~{avg_reviews} reviews avg)"
    elif avg_reviews < 2000:
        return 4, f"Moderate competition (~{avg_reviews} reviews avg)"
    else:
        return 2, f"High competition (~{avg_reviews} reviews avg)"


# ── Excel export ─────────────────────────────────────────────────────────────

def save_excel(results, filename):
    wb = Workbook()
    ws = wb.active
    ws.title = "Baking Tools Opportunities"

    # color scale for opportunity score
    def score_color(score):
        if score >= 8:
            return "00C851"  # green
        elif score >= 6:
            return "FFD700"  # yellow
        elif score >= 4:
            return "FF8800"  # orange
        else:
            return "FF4444"  # red

    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = [
        "Source", "Product", "Source Price", "Source Orders",
        "Alibaba/1688 Link", "Amazon ASINs", "Avg Reviews",
        "Amazon Search Link", "Score", "Notes"
    ]

    # header row
    header_fill = PatternFill("solid", fgColor="2C3E50")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    ws.row_dimensions[1].height = 30

    # data rows
    for row_idx, r in enumerate(results, 2):
        fill = PatternFill("solid", fgColor=score_color(r["opportunity_score"]))
        row_data = [
            r["source"],
            r["product"],
            r["source_price"],
            r["source_orders"],
            r["source_link"],
            r["amazon_asins"],
            r["amazon_avg_reviews"],
            r["amazon_link"],
            r["opportunity_score"],
            r["notes"],
        ]

        for col, value in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col, value=value)
            cell.border = border
            cell.alignment = Alignment(wrap_text=True, vertical="center")

            # make links clickable
            if col == 5 and value:
                cell.hyperlink = value
                cell.value = "View on Source"
                cell.font = Font(color="0563C1", underline="single")
            elif col == 8 and value:
                cell.hyperlink = value
                cell.value = "Search Amazon"
                cell.font = Font(color="0563C1", underline="single")

            # color the score cell
            if col == 9:
                cell.fill = fill
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.row_dimensions[row_idx].height = 40

    # column widths
    col_widths = [12, 40, 14, 16, 18, 50, 14, 18, 8, 35]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    # freeze header row
    ws.freeze_panes = "A2"

    wb.save(filename)


# ── Custom product list input ─────────────────────────────────────────────────

def get_custom_products():
    print("\nPaste your Taobao/1688 product names below (one per line).")
    print("You can include Chinese or English. Press ENTER twice when done.\n")
    lines = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line == "" and lines and lines[-1] == "":
            break
        lines.append(line)

    products = []
    for line in lines:
        line = line.strip()
        if line:
            products.append({
                "source": "Custom (Taobao)",
                "name": line,
                "price": "N/A",
                "orders": "N/A",
                "source_link": "https://s.taobao.com/search?q=" + requests.utils.quote(line),
            })
    return products


# ── Main ─────────────────────────────────────────────────────────────────────

def run():
    print("=" * 65)
    print("BAKING TOOLS: Taobao/1688 vs Amazon Gap Finder")
    print("=" * 65)
    print("\nHow would you like to get products?")
    print("  1. Use default AliExpress + 1688 list")
    print("  2. Paste your own Taobao/1688 product names")
    choice = input("\nEnter 1 or 2: ").strip()

    if choice == "2":
        all_products = get_custom_products()
        if not all_products:
            print("No products entered. Exiting.")
            return
    else:
        aliexpress_products = search_aliexpress("baking tools")
        products_1688 = search_1688("烘焙工具")
        all_products = aliexpress_products + products_1688

    print(f"\nChecking {len(all_products)} products against Amazon...")
    results = []

    for product in all_products:
        asins, amazon_link, avg_reviews = check_amazon(product["name"])
        opportunity_score, notes = score(asins, avg_reviews)

        results.append({
            "source": product["source"],
            "product": product["name"],
            "source_price": product["price"],
            "source_orders": product["orders"],
            "source_link": product["source_link"],
            "amazon_asins": ", ".join(asins) if asins else "NOT FOUND",
            "amazon_avg_reviews": avg_reviews,
            "amazon_link": amazon_link,
            "opportunity_score": opportunity_score,
            "notes": notes,
        })

    results.sort(key=lambda x: x["opportunity_score"], reverse=True)

    print("\n" + "=" * 65)
    print("RESULTS (sorted by opportunity)")
    print("=" * 65)

    for r in results:
        print(f"\n [{r['source']}] {r['product']}")
        print(f"  Price: {r['source_price']}  |  Orders: {r['source_orders']}")
        print(f"  Source Link:  {r['source_link']}")
        print(f"  Amazon ASINs: {r['amazon_asins']}")
        print(f"  Avg Reviews:  {r['amazon_avg_reviews']}")
        print(f"  Amazon Link:  {r['amazon_link']}")
        print(f"  Opportunity:  [{r['opportunity_score']}/10] {r['notes']}")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"baking_tools_results_{timestamp}.xlsx"
    save_excel(results, filename)
    print(f"\nSaved to {filename}")


if __name__ == "__main__":
    run()
