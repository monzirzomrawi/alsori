"""
weftrug_categories_v2.py
========================
استخراج شجرة التصنيفات من weftrug.com بطريقتين مدمجتين:

1. Static menu map: بناء خريطة ثابتة من HTML الذي يظهر في Inspect
   (لأن الموقع يستخدم hdt-lazy-submenu الذي يحمّله JavaScript فقط)
   
2. Shopify Translations API: جلب الأسماء العربية لكل تصنيف

النتيجة: Excel يحتوي على مسار كامل عربي وإنجليزي لكل تصنيف
"""

import sys
import io
import requests
import pandas as pd
from urllib.parse import unquote
import time

# Fix Windows console encoding
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ─────────────────────────────────────────────
# إعدادات
# ─────────────────────────────────────────────
PUBLIC_DOMAIN = "weftrug.com"
SHOP_NAME     = "weftrug"
ACCESS_TOKEN  = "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"
API_VERSION   = "2024-01"
ADMIN_URL     = f"https://{SHOP_NAME}.myshopify.com/admin/api/{API_VERSION}"

HEADERS_API = {
    "X-Shopify-Access-Token": ACCESS_TOKEN,
    "Content-Type": "application/json",
}

# ─────────────────────────────────────────────────────────────────────────────
# الخريطة الثابتة للقائمة (مبنية من HTML Inspect للموقع)
# البنية: parent_en -> list of (child_en, handle)
# handle = slug بدون /en/collections/
# ─────────────────────────────────────────────────────────────────────────────
MENU_EN: list[dict] = [
    # عناصر بسيطة (بدون أبناء)
    {"parent": "All Rugs",        "child": None, "handle": "all-rugs"},
    {"parent": "Shop Best Sellers","child": None, "handle": "best-sellers"},
    {"parent": "Offers & Deals",  "child": None, "handle": "offers"},

    # Room
    {"parent": "Room", "child": "Living Room Rugs",  "handle": "living-room-rugs"},
    {"parent": "Room", "child": "Majlis Rugs",        "handle": "majlis-rugs"},
    {"parent": "Room", "child": "Bedroom Rugs",       "handle": "bedroom-rugs"},
    {"parent": "Room", "child": "Runner Rugs",        "handle": "runner-rugs"},
    {"parent": "Room", "child": "Kids' Rugs",         "handle": "kids-rugs"},
    {"parent": "Room", "child": "Outdoor Rugs",       "handle": "outdoor-rugs"},

    # Size
    {"parent": "Size", "child": "X-Large Rectangle Rug 3.00x4.00", "handle": "3-00-4-00"},
    {"parent": "Size", "child": "Large Rectangle Rug 2.50x3.50",   "handle": "2-50-3-50"},
    {"parent": "Size", "child": "Medium Rectangle Rug 2.00x2.90",  "handle": "2-00-2-90"},
    {"parent": "Size", "child": "Small Rectangle Rug 1.50x2.30",   "handle": "1-50-2-30"},
    {"parent": "Size", "child": "X-Small Rectangle Rug 1.20x1.70", "handle": "1-20-1-70"},
    {"parent": "Size", "child": "Long Runner Rug 1.00x3.00",       "handle": "1-00-3-00"},
    {"parent": "Size", "child": "Medium Runner Rug 1.00x2.00",     "handle": "1-00-2-00"},
    {"parent": "Size", "child": "Small Runner Rug 0.75x1.40",      "handle": "0-75-1-40"},
    {"parent": "Size", "child": "All Rug Sizes",                    "handle": "all-rug-sizes"},

    # Color
    {"parent": "Color", "child": "Grey Rugs",       "handle": "grey-rugs"},
    {"parent": "Color", "child": "Beige Rugs",      "handle": "beige-rugs"},
    {"parent": "Color", "child": "Red Rugs",        "handle": "red-rugs"},
    {"parent": "Color", "child": "Colored Rugs",    "handle": "multicolor-rugs"},
    {"parent": "Color", "child": "Brown Rugs",      "handle": "brown-rugs"},
    {"parent": "Color", "child": "Blue Rugs",       "handle": "blue-rugs"},
    {"parent": "Color", "child": "Gold Rugs",       "handle": "gold-rugs"},
    {"parent": "Color", "child": "Black Rugs",      "handle": "black-rugs"},
    {"parent": "Color", "child": "Cyan Rugs",       "handle": "cyan-rugs"},
    {"parent": "Color", "child": "Pink Rugs",       "handle": "pink-rugs"},
    {"parent": "Color", "child": "All Rug Colors",  "handle": "all-rug-colors"},

    # Style
    {"parent": "Style", "child": "Classic Rugs",           "handle": "classic-rugs"},
    {"parent": "Style", "child": "Modern Rugs",            "handle": "modern-rugs"},
    {"parent": "Style", "child": "Bohemian Rugs",          "handle": "bohemian-rugs"},
    {"parent": "Style", "child": "Sadu Rugs",              "handle": "sadu-rugs"},
    {"parent": "Style", "child": "Kids' Rugs",             "handle": "kids-rugs"},
    {"parent": "Style", "child": "Eastern Red Zulia",      "handle": "eastern-red-rug"},
    {"parent": "Style", "child": "Luxurious Handmade Rugs","handle": "handmade-rugs"},
    {"parent": "Style", "child": "Pray Rugs",              "handle": "prayer-rugs"},
    {"parent": "Style", "child": "Classic French Rugs",    "handle": "classic-french-rug"},
    {"parent": "Style", "child": "Rug Styles",             "handle": "rug-styles"},

    # Country
    {"parent": "Country", "child": "Saudi Rugs",         "handle": "saudi-rugs"},
    {"parent": "Country", "child": "Turkish Rugs",        "handle": "turkish-rugs"},
    {"parent": "Country", "child": "Belgian Rugs",        "handle": "belgian-rugs"},
    {"parent": "Country", "child": "Handmade Kashan Rugs","handle": "kashan-handmade"},
    {"parent": "Country", "child": "Country of Origin",   "handle": "country-of-origin-rugs"},
]


# ─────────────────────────────────────────────
# جلب كل التصنيفات من Shopify Admin REST API
# ─────────────────────────────────────────────
def fetch_all_collections() -> dict[str, dict]:
    """
    يجلب كل التصنيفات من Shopify REST API.
    يعيد dict مفتاحه handle التصنيف.
    """
    print("  -> جلب التصنيفات من Shopify Admin API...")
    collections = {}
    url = f"{ADMIN_URL}/collections.json?limit=250&fields=id,handle,title"

    while url:
        resp = requests.get(url, headers=HEADERS_API, timeout=30, verify=False)
        if resp.status_code != 200:
            print(f"  [!] خطأ في API ({resp.status_code}): {resp.text[:200]}")
            # محاولة custom_collections و smart_collections منفصلين
            break
        for col in resp.json().get("collections", []):
            handle = col.get("handle", "")
            collections[handle] = {
                "col_id":   col.get("id"),
                "en_title": col.get("title", ""),
                "ar_title": "",
            }
        url = _next_page(resp.headers.get("Link", ""))
        if url:
            time.sleep(0.3)

    # إذا لم تنجح collections.json جرّب كل نوع على حدة
    if not collections:
        for endpoint in ("custom_collections", "smart_collections"):
            url = f"{ADMIN_URL}/{endpoint}.json?limit=250&fields=id,handle,title"
            while url:
                resp = requests.get(url, headers=HEADERS_API, timeout=30, verify=False)
                if resp.status_code != 200:
                    break
                for col in resp.json().get(endpoint, []):
                    handle = col.get("handle", "")
                    if handle not in collections:
                        collections[handle] = {
                            "col_id":   col.get("id"),
                            "en_title": col.get("title", ""),
                            "ar_title": "",
                        }
                url = _next_page(resp.headers.get("Link", ""))
                if url:
                    time.sleep(0.3)

    print(f"  [OK] تم جلب {len(collections)} تصنيف")
    return collections


def fetch_ar_translations(collections: dict[str, dict]) -> None:
    """
    يجلب الترجمات العربية لعناوين التصنيفات.
    يحاول REST API أولاً، ثم يزور الصفحة مباشرة كـ fallback.
    """
    print("  -> جلب الترجمات العربية...")
    
    # محاولة REST translations API
    translated_via_api = 0
    for handle, info in collections.items():
        col_id = info.get("col_id")
        if not col_id:
            continue
        tr_url = (
            f"{ADMIN_URL}/translations.json"
            f"?resource_id={col_id}&resource_type=Collection&locale=ar"
        )
        try:
            resp = requests.get(tr_url, headers=HEADERS_API, timeout=10, verify=False)
            if resp.status_code == 200:
                for t in resp.json().get("translations", []):
                    if t.get("key") == "title" and t.get("value"):
                        info["ar_title"] = t["value"]
                        translated_via_api += 1
                        break
            elif resp.status_code == 401:
                print("  [!] التوكن لا يملك صلاحية Translations API - سيتم استخدام صفحات الموقع")
                break
        except Exception:
            pass
        time.sleep(0.1)

    print(f"  -> تمت ترجمة {translated_via_api} تصنيف عبر API")

    # Fallback: جلب اسم التصنيف العربي من صفحة الموقع العربي
    missing = [h for h, v in collections.items() if not v["ar_title"]]
    if missing:
        print(f"  -> جلب {len(missing)} تصنيف من صفحات الموقع العربي...")
        ar_session = requests.Session()
        ar_session.headers.update({
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Accept-Language": "ar,ar-SA;q=0.9",
        })
        ar_session.verify = False

        done = 0
        for handle in missing:
            url = f"https://{PUBLIC_DOMAIN}/collections/{handle}"
            try:
                resp = ar_session.get(url, timeout=12)
                if resp.status_code == 200:
                    from bs4 import BeautifulSoup
                    soup = BeautifulSoup(resp.text, "html.parser")
                    # محاولة 1: h1 في صفحة التصنيف
                    h1 = soup.find("h1")
                    if h1:
                        text = h1.get_text(strip=True)
                        if text and text.lower() not in ("weft", "ويفت", ""):
                            collections[handle]["ar_title"] = text
                            done += 1
                            time.sleep(0.2)
                            continue
                    # محاولة 2: عنوان الصفحة
                    title_tag = soup.find("title")
                    if title_tag:
                        title_text = title_tag.get_text(strip=True).split("|")[0].strip()
                        if title_text:
                            collections[handle]["ar_title"] = title_text
                            done += 1
            except Exception:
                pass
            time.sleep(0.2)

        print(f"  [OK] تم جلب {done} ترجمة من صفحات الموقع")

    total_ar = sum(1 for v in collections.values() if v["ar_title"])
    print(f"  [OK] إجمالي التصنيفات المترجمة: {total_ar}/{len(collections)}")


def fetch_extra_en_titles(collections: dict[str, dict]) -> None:
    """
    يجلب العناوين الإنجليزية لجميع التصنيفات غير الموجودة في القائمة الرئيسية.
    يزور الصفحة الإنجليزية https://weftrug.com/en/collections/{handle}
    ويستخرج الاسم بدقة من:
    <div class="... hdt-heading-liquid ...">
    ثم كـ fallback من h1 أو title tag أو تنسيق الـ handle.
    """
    in_menu_handles = {e["handle"] for e in MENU_EN}
    missing_handles = [h for h in collections.keys() if h not in in_menu_handles]
    
    print(f"  -> جلب العناوين الإنجليزية لـ {len(missing_handles)} تصنيف خارج القائمة الرئيسية...")
    en_session = requests.Session()
    en_session.verify = False
    en_session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/114.0.0.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9",
    })
    
    done = 0
    for handle in missing_handles:
        url = f"https://{PUBLIC_DOMAIN}/en/collections/{handle}"
        en_title = ""
        try:
            resp = en_session.get(url, timeout=12)
            if resp.status_code == 200:
                soup = BeautifulSoup(resp.text, "html.parser")
                
                # 1. المحدد المطلوب بدقة: div.hdt-heading-liquid
                el = soup.find(class_=lambda c: c and "hdt-heading-liquid" in c)
                if el:
                    for s in el.find_all("style"):
                        s.decompose()
                    text = el.get_text(strip=True)
                    # التأكد من أنه ليس نصاً عاماً أو عربياً فقط
                    if text and text.lower() not in ("weft", "ويفت", "404"):
                        if not all('\u0600' <= char <= '\u06FF' or char in ' 0123456789.,-' for char in text.strip()):
                            en_title = text
                
                # 2. محاولة h1
                if not en_title:
                    h1 = soup.find("h1")
                    if h1:
                        text = h1.get_text(strip=True)
                        if text and text.lower() not in ("weft", "ويفت", "404", "page not found"):
                            if not all('\u0600' <= char <= '\u06FF' or char in ' 0123456789.,-' for char in text.strip()):
                                en_title = text
                
                # 3. محاولة title tag
                if not en_title:
                    t = soup.find("title")
                    if t:
                        raw = t.get_text(strip=True)
                        for sep in ["|", "–", "-", "·", "•"]:
                            if sep in raw:
                                raw = raw.split(sep)[0].strip()
                                break
                        if raw and raw.lower() not in ("weft", "ويفت", "404", "page not found"):
                            if not all('\u0600' <= char <= '\u06FF' or char in ' 0123456789.,-' for char in raw.strip()):
                                en_title = raw
        except Exception as e:
            print(f"DEBUG Exception for {handle}: {e}")
            
        print(f"DEBUG {handle}: before cleanup en_title = {repr(en_title)}")
            
        # تنظيف أي فواصل متبقية من عنوان الصفحة مثل | WEFT Rug
        if en_title:
            for sep in ["|", "–", "-", "·", "•"]:
                if sep in en_title and ("weft" in en_title.lower() or "shop online" in en_title.lower()):
                    en_title = en_title.split(sep)[0].strip()
                    break

        # fallback إذا كان الـ handle إنجليزياً ولم نجد عنواناً إنجليزياً في الصفحة
        if not en_title and not any('\u0600' <= char <= '\u06FF' for char in handle):
            en_title = handle.replace("-", " ").title()
            
        if en_title:
            collections[handle]["en_title"] = en_title
            done += 1
            
        time.sleep(0.15)
        
    print(f"  [OK] تم استخراج {done} عنوان إنجليزي بنجاح من صفحات التصنيف")




def _next_page(link_header: str) -> str | None:
    if not link_header:
        return None
    for part in link_header.split(","):
        if 'rel="next"' in part:
            return part.split(";")[0].strip().strip("<>")
    return None


# ─────────────────────────────────────────────
# الخريطة العربية لأسماء أقسام القائمة الرئيسية
# (الأقسام نفسها ليست تصنيفات Shopify، هي فقط عناوين مجموعات)
# ─────────────────────────────────────────────
PARENT_AR_NAMES = {
    "All Rugs":         "جميع السجاد",
    "Shop Best Sellers":"السجاد الأكثر مبيعًا",
    "Offers & Deals":   "العروض والتخفيضات",
    "Room":             "المكان",
    "Size":             "المقاس",
    "Color":            "اللون",
    "Style":            "النمط",
    "Country":          "بلد المنشأ",
}


# ─────────────────────────────────────────────
# بناء الجدول النهائي
# ─────────────────────────────────────────────
def build_table(collections: dict[str, dict]) -> pd.DataFrame:
    rows = []
    seen_handles: set[str] = set()

    for entry in MENU_EN:
        handle = entry["handle"]
        parent_en = entry["parent"]
        child_en  = entry.get("child") or ""

        parent_ar = PARENT_AR_NAMES.get(parent_en, parent_en)

        # جلب بيانات التصنيف من API
        col_data = collections.get(handle, {})
        en_title_api = col_data.get("en_title", "")
        ar_title_api = col_data.get("ar_title", "")

        # الاسم الإنجليزي: من child_en أو en_title_api
        en_name = child_en or en_title_api or parent_en
        # الاسم العربي: من API أو يبقى فارغًا
        ar_name = ar_title_api

        # بناء مسار التصنيف
        if child_en:
            en_path = f"{parent_en} > {en_name}"
            ar_path = f"{parent_ar} > {ar_name}" if ar_name else f"{parent_ar} > {en_name}"
        else:
            en_path = parent_en
            ar_path = parent_ar

        # الروابط
        ar_url = f"https://{PUBLIC_DOMAIN}/collections/{handle}"
        en_url = f"https://{PUBLIC_DOMAIN}/en/collections/{handle}"

        is_duplicate = handle in seen_handles
        seen_handles.add(handle)

        rows.append({
            "مسار التصنيف (عربي)":      ar_path,
            "مسار التصنيف (إنجليزي)":   en_path,
            "اسم التصنيف (عربي)":       ar_name,
            "اسم التصنيف (إنجليزي)":    en_name,
            "Handle":                    handle,
            "الرابط العربي":            unquote(ar_url),
            "الرابط الإنجليزي":         unquote(en_url),
            "ملاحظة":                   "يظهر في أكثر من قسم" if is_duplicate else "",
        })

    # إضافة التصنيفات الموجودة في API لكن ليست في القائمة
    in_menu_handles = {e["handle"] for e in MENU_EN}
    extra_count = 0
    for handle, col_data in sorted(collections.items(), key=lambda x: x[0]):
        if handle in in_menu_handles:
            continue
        en_name = col_data.get("en_title", handle)
        ar_name = col_data.get("ar_title", "")
        ar_url = f"https://{PUBLIC_DOMAIN}/collections/{handle}"
        en_url = f"https://{PUBLIC_DOMAIN}/en/collections/{handle}"
        rows.append({
            "مسار التصنيف (عربي)":      ar_name or en_name,
            "مسار التصنيف (إنجليزي)":   en_name,
            "اسم التصنيف (عربي)":       ar_name,
            "اسم التصنيف (إنجليزي)":    en_name,
            "Handle":                    handle,
            "الرابط العربي":            unquote(ar_url),
            "الرابط الإنجليزي":         unquote(en_url),
            "ملاحظة":                   "غير موجود في القائمة الرئيسية",
        })
        extra_count += 1

    if extra_count:
        print(f"  [OK] تم إضافة {extra_count} تصنيف إضافي غير موجود في القائمة الرئيسية")

    return pd.DataFrame(rows)


# ─────────────────────────────────────────────
# تنسيق ملف Excel
# ─────────────────────────────────────────────
def save_excel(df: pd.DataFrame, filename: str) -> None:
    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="التصنيفات")
        ws = writer.sheets["التصنيفات"]

        # تعريض الأعمدة تلقائيًا
        for col_cells in ws.columns:
            max_len = max(
                (len(str(cell.value)) if cell.value else 0) for cell in col_cells
            )
            ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 4, 60)

        # تثبيت الصف الأول
        ws.freeze_panes = "A2"

    print(f"  [OK] تم حفظ الملف: {filename} ({len(df)} صف)")


# ─────────────────────────────────────────────
# main
# ─────────────────────────────────────────────
def main():
    print("=" * 65)
    print("  مُستخرِج تصنيفات weftrug.com v2")
    print("=" * 65)

    # 1. جلب التصنيفات من Shopify
    print("\n[1/3] جلب التصنيفات من Shopify Admin API...")
    collections = fetch_all_collections()

    # 2. جلب الترجمات العربية
    print("\n[2/4] جلب الترجمات العربية...")
    if collections:
        fetch_ar_translations(collections)
    else:
        print("  [!] لم يتم جلب أي تصنيف من API - سيتم استخدام القائمة الثابتة فقط")

    # 3. جلب العناوين الإنجليزية للتصنيفات الإضافية خارج القائمة
    print("\n[3/4] جلب العناوين الإنجليزية للتصنيفات الإضافية...")
    if collections:
        fetch_extra_en_titles(collections)

    # 4. بناء وتصدير الجدول
    print("\n[4/4] بناء الجدول وتصديره...")
    df = build_table(collections)

    # فرز بمسار التصنيف العربي
    df = df.sort_values(
        ["مسار التصنيف (عربي)", "مسار التصنيف (إنجليزي)"]
    ).reset_index(drop=True)

    output_file = "weftrug_categories_final.xlsx"
    save_excel(df, output_file)

    print("\n" + "=" * 65)
    print("  [OK] اكتملت العملية بنجاح!")
    print(f"  عدد التصنيفات الكلي: {len(df)}")
    print(f"  الملف: {output_file}")
    print("=" * 65)

    # عرض نتائج
    print("\nعينة (أول 20 صف):")
    sample = df[["مسار التصنيف (عربي)", "مسار التصنيف (إنجليزي)", "Handle"]].head(20)
    print(sample.to_string(index=False))


if __name__ == "__main__":
    main()
