from __future__ import annotations

import base64
import hashlib
import io
import json
import os
import re
import threading
import time
from datetime import date, datetime
from zoneinfo import ZoneInfo
from pathlib import Path
from urllib.parse import quote, urljoin

import pdfplumber
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont

try:
    from openai import OpenAI
except Exception:
    OpenAI = None

APP_ROOT = Path(__file__).resolve().parent
STATIC_DIR = APP_ROOT / "static"
GENERATED_DIR = Path(os.getenv("GENERATED_DIR", APP_ROOT / "generated"))
GENERATED_DIR.mkdir(parents=True, exist_ok=True)

UA = {"User-Agent": "KyushokuTray/3.0 (+school lunch viewer)"}
CACHE: dict[str, dict] = {}
CACHE_TTL = int(os.getenv("CACHE_TTL_SECONDS", "1800"))
IMAGE_MODEL = os.getenv("OPENAI_IMAGE_MODEL", "gpt-image-2.5-flare")
IMAGE_QUALITY = os.getenv("OPENAI_IMAGE_QUALITY", "medium")
IMAGE_SIZE = os.getenv("OPENAI_IMAGE_SIZE", "1024x1024")
IMAGE_LOCKS: dict[str, threading.Lock] = {}
IMAGE_LOCKS_GUARD = threading.Lock()

SOURCES = {
    "kawasaki": "https://www.city.kawasaki.jp/880/page/0000087526.html",
    "kawasaki_menu_page": "https://www.city.kawasaki.jp/880/page/0000037906.html",
    "kawasaki_origin": "https://kawasaki-kyushokukai.or.jp/",
    "mihara": "https://www.city.mihara.hiroshima.jp/soshiki/43/index.html",
    "mihara_education": "https://www.city.mihara.hiroshima.jp/life/1/31/index.html",
    "mihara_origin": "https://www.city.mihara.hiroshima.jp/soshiki/43/155560.html",
    "kagoshima": "https://www.city.kagoshima.lg.jp/kyoiku/kyoiku/kyusyokucent/20170601/kondate/tyutanikondate.html",
}

CITY_LABEL = {"kawasaki": "川崎市", "mihara": "三原市", "kagoshima": "鹿児島市"}

DEMO = {
    ("kawasaki", "2026-12-07", "elementary-B"): {
        "city": "川崎市", "variant": "小学校 B地区（幸区・多摩区・麻生区）", "date": "2026-12-07",
        "dishes": [
            {"name":"麦ごはん","category":"staple","ingredients":[{"name":"精白米","amount":None,"unit":None,"origin":None}],"nutrition":{},"nutrition_scope":"料理別の公式値"},
            {"name":"ハンバーグ梨ソース","category":"main","ingredients":[],"nutrition":{},"nutrition_scope":"料理別の公式値"},
            {"name":"ポテトサラダ","category":"side","ingredients":[],"nutrition":{},"nutrition_scope":"料理別の公式値"},
            {"name":"春雨スープ","category":"soup","ingredients":[],"nutrition":{},"nutrition_scope":"料理別の公式値"},
            {"name":"牛乳","category":"milk","ingredients":[{"name":"牛乳","amount":None,"unit":None,"origin":None}],"nutrition":{},"nutrition_scope":"料理別の公式値"},
        ],
        "meal_nutrition": {"energy_kcal": None, "protein_g": None},
        "monthly_nutrition": {}, "source_url": SOURCES["kawasaki"], "origin_source_url": SOURCES["kawasaki_origin"], "demo": True,
    },
    ("mihara", "2026-12-07", "east"): {
        "city":"三原市","variant":"東部共同調理場・小学校","date":"2026-12-07",
        "dishes":[
            {"name":"ごはん","category":"staple","ingredients":[],"nutrition":{},"nutrition_scope":"料理別値は未公表"},
            {"name":"キムチチゲ","category":"soup","ingredients":[],"nutrition":{},"nutrition_scope":"料理別値は未公表"},
            {"name":"ちくわのサラダ","category":"side","ingredients":[],"nutrition":{},"nutrition_scope":"料理別値は未公表"},
            {"name":"牛乳","category":"milk","ingredients":[],"nutrition":{},"nutrition_scope":"料理別値は未公表"},
        ],
        "meal_ingredients":["ぎゅうにゅう","ぶたにく","とうふ","あぶらあげ","ちくわ","こんにゃく","はくさい","キムチ","にんじん","ごぼう","しろねぎ","にんにく","キャベツ","コーン","こめ","ごまあぶら","さとう","ごま"],
        "meal_nutrition":{"energy_kcal":538,"protein_g":21.7},
        "monthly_nutrition":{"energy_kcal":576,"protein_g":23.0,"fat_g":18.4,"calcium_mg":335,"magnesium_mg":78,"iron_mg":2.6,"zinc_mg":2.5,"fiber_g":4.9,"vitamin_a_ug":218,"vitamin_b1_mg":0.41,"vitamin_b2_mg":0.40,"vitamin_c_mg":12,"salt_g":2.1},
        "source_url":"https://www.city.mihara.hiroshima.jp/site/kyouiku/155562.html","origin_source_url":SOURCES["mihara_origin"],"demo":True,
    },
    ("kagoshima", "2026-12-07", "A"): {
        "city":"鹿児島市","variant":"Aブロック","date":"2026-12-07",
        "dishes":[
            {"name":"牛乳","category":"milk","ingredients":[{"name":"ぎゅうにゅう","origin":None}],"nutrition":{},"nutrition_scope":"料理別値は未公表"},
            {"name":"ごはん","category":"staple","ingredients":[{"name":"こめ","origin":None},{"name":"きょうかまい","origin":None}],"nutrition":{},"nutrition_scope":"料理別値は未公表"},
            {"name":"はくさいととうふのちゅうかに","category":"main","ingredients":[],"nutrition":{},"nutrition_scope":"料理別値は未公表"},
            {"name":"コーンシュウマイ","category":"side","ingredients":[],"nutrition":{},"nutrition_scope":"料理別値は未公表"},
        ],
        "meal_nutrition":{"energy_kcal":614,"protein_g":23.3},
        "monthly_nutrition":{},"source_url":SOURCES["kagoshima"],"origin_source_url":SOURCES["kagoshima"],"demo":True,
    }
}


def reiwa_year(y: int) -> int:
    return y - 2018


def norm(s) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip()


def norm_key(s) -> str:
    s = norm(s).lower()
    s = re.sub(r"[（(].*?[）)]", "", s)
    s = re.sub(r"[・･\s]", "", s)
    return s


def http_get(url: str, timeout: int = 30) -> requests.Response:
    r = requests.get(url, headers=UA, timeout=timeout)
    r.raise_for_status()
    return r


def cached(key: str, loader):
    now = time.time()
    hit = CACHE.get(key)
    if hit and now - hit["time"] < CACHE_TTL:
        return hit["value"]
    value = loader()
    CACHE[key] = {"time": now, "value": value}
    return value


def category_for(name: str) -> str:
    s = norm(name)
    if re.search(r"牛乳|ぎゅうにゅう|ミルク", s): return "milk"
    if re.search(r"ゼリー|プリン|ヨーグルト|みかん|りんご|バナナ|ケーキ|ジャム|タルト|デザート", s): return "dessert"
    if re.search(r"スープ|みそしる|味噌汁|汁|シチュー|チゲ|鍋|ポトフ|フォー|ラーメン|ちゃんぽん", s): return "soup"
    if re.search(r"サラダ|あえ|和え|おひたし|ナムル|ソテー|きんぴら|漬|酢あえ|ごまずあえ", s): return "side"
    if re.search(r"ごはん|御飯|ライス|パン|うどん|めん|麺|スパゲ|パスタ|すし|丼|ピラフ|ジャンバラヤ", s): return "staple"
    return "main"


def with_image_urls(meal: dict, city_code: str, variant_code: str) -> dict:
    out = json.loads(json.dumps(meal, ensure_ascii=False))
    for dish in out.get("dishes", []):
        dish["image_url"] = (
            "/api/dish-image?city=" + quote(city_code) + "&date=" + quote(out["date"]) +
            "&variant=" + quote(variant_code) + "&dish=" + quote(dish["name"])
        )
    return out


def parse_date_cell(v, target_year: int | None = None, target_month: int | None = None):
    """Parse the various date formats used by municipal spreadsheets.

    Kawasaki sometimes stores only the day number (e.g. 7 / "7日") in the
    提供日 column, so target_month is used to reconstruct the full date.
    """
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        d = int(v)
        if 1 <= d <= 31 and target_year and target_month:
            try: return date(target_year, target_month, d)
            except ValueError: return None
    s = norm(v)
    m = re.search(r"(?:(\d{4})[./年-])?(\d{1,2})[./月-](\d{1,2})", s)
    if m:
        y = int(m.group(1) or target_year or date.today().year)
        return date(y, int(m.group(2)), int(m.group(3)))
    m = re.fullmatch(r"(\d{1,2})\s*日?", s)
    if m and target_year and target_month:
        try: return date(target_year, target_month, int(m.group(1)))
        except ValueError: return None
    return None


# ---------- Kawasaki ----------

def kawasaki_xlsx_url(target: date) -> str:
    page = http_get(SOURCES["kawasaki"])
    soup = BeautifulSoup(page.text, "html.parser")
    label = f"令和{reiwa_year(target.year)}年{target.month}月"
    marker = soup.find(string=re.compile("小学校の給食献立表"))
    if marker:
        for a in marker.parent.find_all_next("a", href=True):
            txt = norm(a.get_text(" ", strip=True))
            if "特別支援学校の給食献立表" in txt:
                break
            if label in txt and ".xlsx" in a["href"].lower():
                return urljoin(page.url, a["href"])
    for a in soup.find_all("a", href=True):
        if label in norm(a.get_text(" ", strip=True)) and ".xlsx" in a["href"].lower():
            return urljoin(page.url, a["href"])
    raise RuntimeError("川崎市の当月小学校XLSXが見つかりません。")


def kawasaki_origin_map(target: date) -> tuple[dict[str, str], str]:
    # Best effort: the School Lunch Association publishes monthly origins.
    try:
        home = http_get(SOURCES["kawasaki_origin"])
        soup = BeautifulSoup(home.text, "html.parser")
        candidates = []
        for a in soup.find_all("a", href=True):
            txt = norm(a.get_text(" ", strip=True))
            if str(target.month) + "月" in txt and "産地" in txt:
                candidates.append(urljoin(home.url, a["href"]))
        if not candidates:
            return {}, SOURCES["kawasaki_origin"]
        page = http_get(candidates[0])
        if "pdf" in page.headers.get("content-type", "").lower() or candidates[0].lower().endswith(".pdf"):
            return parse_origin_pdf(page.content), candidates[0]
        soup2 = BeautifulSoup(page.text, "html.parser")
        for a in soup2.find_all("a", href=True):
            txt = norm(a.get_text(" ", strip=True))
            if "小学校" in txt and ("産地" in txt or ".pdf" in a["href"].lower()):
                u = urljoin(page.url, a["href"])
                r = http_get(u)
                if "pdf" in r.headers.get("content-type", "").lower() or u.lower().endswith(".pdf"):
                    return parse_origin_pdf(r.content), u
        return {}, candidates[0]
    except Exception:
        return {}, SOURCES["kawasaki_origin"]


def parse_origin_pdf(data: bytes) -> dict[str, str]:
    mapping: dict[str, str] = {}
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables() or []:
                for row in table or []:
                    vals = [norm(x) for x in (row or []) if norm(x)]
                    if len(vals) < 2: continue
                    for i in range(0, len(vals)-1, 2):
                        food, origin = vals[i], vals[i+1]
                        if food and origin and len(food) <= 30 and not re.search(r"種類|産地|食材", food):
                            mapping[norm_key(food)] = origin
    return mapping


def kawasaki_menu(target: date, variant: str) -> dict:
    xlsx_url = kawasaki_xlsx_url(target)
    wb = load_workbook(io.BytesIO(http_get(xlsx_url).content), data_only=True, read_only=True)
    code = variant.split("-")[-1].upper() if variant else "B"
    preferred = [ws for ws in wb.worksheets if code in ws.title.upper()]
    sheets = preferred + [ws for ws in wb.worksheets if ws not in preferred]

    dishes: dict[str, dict] = {}
    meal_energy = meal_protein = None
    for ws in sheets:
        rows = list(ws.iter_rows(values_only=True))
        header_i = None
        cols = {}
        for i, row in enumerate(rows[:40]):
            vals = [norm(v) for v in row]
            for j, v in enumerate(vals):
                if "提供日" in v or v == "日付": cols.setdefault("date", j)
                if "献立名" in v: cols.setdefault("menu", j)
                if "使用食材名" in v or "食材名" in v: cols.setdefault("ingredient", j)
                if "使用食材量" in v or "使用量" in v: cols.setdefault("amount", j)
                if "エネルギー" in v: cols.setdefault("energy", j)
                if "たんぱく質" in v or "タンパク質" in v: cols.setdefault("protein", j)
            if "date" in cols and "menu" in cols:
                header_i = i; break
        if header_i is None:
            continue
        current_date = None
        current_menu = None
        for row in rows[header_i+1:]:
            if cols["date"] < len(row) and row[cols["date"]] not in (None, ""):
                current_date = parse_date_cell(row[cols["date"]], target.year, target.month)
            if cols["menu"] < len(row) and row[cols["menu"]] not in (None, ""):
                current_menu = norm(row[cols["menu"]])
            if current_date != target or not current_menu:
                continue
            d = dishes.setdefault(current_menu, {
                "name": current_menu, "category": category_for(current_menu), "ingredients": [],
                "nutrition": {}, "nutrition_scope": "料理別の公式値"
            })
            if "ingredient" in cols and cols["ingredient"] < len(row):
                ing = norm(row[cols["ingredient"]])
                if ing:
                    amount = row[cols["amount"]] if "amount" in cols and cols["amount"] < len(row) else None
                    d["ingredients"].append({"name": ing, "amount": amount, "unit": "g" if isinstance(amount,(int,float)) else None, "origin": None})
            if "energy" in cols and cols["energy"] < len(row) and row[cols["energy"]] not in (None, ""):
                try: d["nutrition"]["energy_kcal"] = float(row[cols["energy"]])
                except Exception: pass
            if "protein" in cols and cols["protein"] < len(row) and row[cols["protein"]] not in (None, ""):
                try: d["nutrition"]["protein_g"] = float(row[cols["protein"]])
                except Exception: pass
        if dishes:
            break

    if not dishes:
        raise RuntimeError("川崎市の対象日の献立を抽出できませんでした。")

    origins, origin_source = kawasaki_origin_map(target)
    for d in dishes.values():
        for ing in d["ingredients"]:
            ing["origin"] = origins.get(norm_key(ing["name"]))
        if d["nutrition"].get("energy_kcal"):
            meal_energy = (meal_energy or 0) + d["nutrition"]["energy_kcal"]
        if d["nutrition"].get("protein_g"):
            meal_protein = (meal_protein or 0) + d["nutrition"]["protein_g"]

    label = {"A":"小学校 A地区（川崎区・中原区）","B":"小学校 B地区（幸区・多摩区・麻生区）","C":"小学校 C地区（高津区・宮前区）"}.get(code, variant)
    return {
        "city":"川崎市", "variant":label, "date":target.isoformat(), "dishes":list(dishes.values()),
        "meal_nutrition":{"energy_kcal": meal_energy, "protein_g": meal_protein}, "monthly_nutrition":{},
        "source_url":xlsx_url, "origin_source_url":origin_source, "updated_at":datetime.now().isoformat(timespec="seconds")
    }


# ---------- Mihara ----------

def mihara_today_page(target: date) -> str:
    """Find the current month's official '今日の給食' page.

    In Dec 2026 the current page is linked from the School Education category,
    while the older School Lunch department index can lag behind. Search both.
    """
    label = f"令和{reiwa_year(target.year)}年{target.month}月分"
    pages = [SOURCES.get("mihara_education"), SOURCES["mihara"]]
    for base in [x for x in pages if x]:
        try:
            page = http_get(base)
            soup = BeautifulSoup(page.text, "html.parser")
            for a in soup.find_all("a", href=True):
                txt = norm(a.get_text(" ", strip=True))
                if label in txt and "東部共同調理場" in txt and "今日の給食" in txt:
                    return urljoin(page.url, a["href"])
        except Exception:
            continue
    raise RuntimeError("三原市の当月『今日の給食』ページが見つかりません。")


def _jp_digits(s: str) -> str:
    return str(s).translate(str.maketrans("０１２３４５６７８９", "0123456789"))


def mihara_parse_today_page(page_url: str, target: date) -> list[str]:
    page = http_get(page_url)
    soup = BeautifulSoup(page.text, "html.parser")
    # headings are like '12月8日（火曜日）'; normalize spaces/full-width digits.
    heading = None
    for h in soup.find_all(["h2", "h3", "h4"]):
        txt = norm(_jp_digits(h.get_text(" ", strip=True)))
        if re.search(rf"{target.month}\s*月\s*{target.day}\s*日", txt):
            heading = h
            break
    if not heading:
        raise RuntimeError("三原市の『今日の給食』ページに対象日の記載がありません。")

    candidates = []
    node = heading
    # Collect text until the next date heading. The menu is normally one comma-separated paragraph.
    for nxt in heading.find_all_next():
        if nxt is heading:
            continue
        if getattr(nxt, "name", None) in {"h2", "h3", "h4"}:
            txt = norm(_jp_digits(nxt.get_text(" ", strip=True)))
            if re.search(r"\d{1,2}\s*月\s*\d{1,2}\s*日", txt):
                break
        if getattr(nxt, "name", None) not in {"p", "div", "span"}:
            continue
        txt = norm(nxt.get_text(" ", strip=True))
        if not txt or "ただ今ご覧頂けません" in txt or "Image" in txt:
            continue
        if "、" in txt or "," in txt or "，" in txt:
            candidates.append(txt)
            # Menu lines on this page are short and comma-separated; use the first credible one.
            if len(txt) <= 180:
                break
    if not candidates:
        raise RuntimeError("三原市の対象日の献立名を抽出できませんでした。")
    line = min(candidates, key=len)
    items = [norm(x) for x in re.split(r"[、,，]", line) if norm(x)]
    # Filter obvious page UI fragments while preserving actual dish names.
    items = [x for x in items if len(x) <= 45 and not re.search(r"お問い合わせ|印刷|更新日|記事ID", x)]
    if not items:
        raise RuntimeError("三原市の対象日の献立名を抽出できませんでした。")
    return items


def mihara_origin_map(target: date) -> tuple[dict[str,str], str]:
    try:
        page = http_get(SOURCES["mihara_origin"])
        soup = BeautifulSoup(page.text, "html.parser")
        month_txt = f"{target.month}月"
        links = [a for a in soup.find_all("a", href=True) if month_txt in norm(a.get_text(" ", strip=True)) and "産地" in norm(a.get_text(" ", strip=True))]
        if not links: return {}, SOURCES["mihara_origin"]
        u = urljoin(page.url, links[-1]["href"])
        r = http_get(u)
        return parse_origin_pdf(r.content), u
    except Exception:
        return {}, SOURCES["mihara_origin"]


def mihara_menu(target: date, variant: str) -> dict:
    # The current official daily page is for the East joint kitchen. Do not invent
    # West/North menus when the city does not publish equivalent daily pages.
    if variant not in ("", "east", None):
        raise RuntimeError("三原市は現在、公式サイトで日別に確認できる東部共同調理場のみ表示しています。")
    page_url = mihara_today_page(target)
    menu_names = mihara_parse_today_page(page_url, target)
    origins, origin_source = mihara_origin_map(target)
    dishes = []
    for name in menu_names:
        dishes.append({
            "name": name,
            "category": category_for(name),
            "ingredients": [],
            "nutrition": {},
            "nutrition_scope": "料理別の栄養値・材料量は『今日の給食』ページでは未公表"
        })
    return {
        "city":"三原市", "variant":"東部共同調理場", "date":target.isoformat(), "dishes":dishes,
        "meal_ingredients": [], "meal_nutrition": {}, "monthly_nutrition": {},
        "source_url":page_url, "origin_source_url":origin_source,
        "updated_at":datetime.now().isoformat(timespec="seconds")
    }


# ---------- Kagoshima ----------

def kagoshima_pdf_url(target: date, block: str) -> str:
    """Find the official block PDF, with a direct current-month fallback.

    Kagoshima currently publishes files such as documents/12a.pdf. The page
    headings are not always easy to traverse reliably with BeautifulSoup, so
    verify the predictable official URL when DOM discovery misses it.
    """
    page = http_get(SOURCES["kagoshima"])
    soup = BeautifulSoup(page.text, "html.parser")
    heading = f"令和{reiwa_year(target.year)}年{target.month}月分予定献立"
    # First: walk all elements in document order after the heading.
    marker = None
    for tag in soup.find_all(["h2", "h3", "h4", "p", "div"]):
        if heading in norm(tag.get_text(" ", strip=True)):
            marker = tag
            break
    if marker:
        for a in marker.find_all_next("a", href=True):
            txt = norm(a.get_text(" ", strip=True))
            if f"{block.upper()}ブロック献立" in txt:
                return urljoin(page.url, a["href"])
            # stop only after reaching the next month's heading
            parent_txt = norm(a.parent.get_text(" ", strip=True)) if a.parent else txt
            if "月分予定献立" in parent_txt and heading not in parent_txt and re.search(r"令和\d+年", parent_txt):
                break
    # Fallback used by the current official page (e.g. .../documents/12a.pdf).
    direct = urljoin(page.url, f"documents/{target.month}{block.lower()}.pdf")
    try:
        r = http_get(direct)
        ctype = r.headers.get("content-type", "").lower()
        if "pdf" in ctype or r.content[:4] == b"%PDF":
            return direct
    except Exception:
        pass
    raise RuntimeError("鹿児島市の対象月・ブロックPDFが見つかりません。")

def split_numbered(text: str):
    parts = []
    ms = list(re.finditer(r"([①②③④⑤⑥])", text))
    for i,m in enumerate(ms):
        end = ms[i+1].start() if i+1 < len(ms) else len(text)
        val = norm(text[m.end():end])
        if val: parts.append((m.group(1), val))
    return parts


def kagoshima_parse_pdf(data: bytes, target: date) -> tuple[list[dict], dict, dict[str,str]]:
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        p = pdf.pages[0]
        settings = {"vertical_strategy":"lines","horizontal_strategy":"lines","intersection_tolerance":5,"snap_tolerance":4,"join_tolerance":4}
        tables = p.extract_tables(settings) or []
        menu_number_to_name = {}
        ing_by_num: dict[str,list[str]] = {}
        nutrition = {"energy_kcal":None,"protein_g":None}
        found = False
        for table in tables:
            for r_idx,row in enumerate(table or []):
                for c_idx,cell in enumerate(row or []):
                    t = norm(cell)
                    if not t: continue
                    if re.search(rf"(?:^|\s){target.day}(?:\s|$)", t) and re.search(r"[①②③④⑤⑥]", t):
                        # Menu cell: first occurrence of each numbered phrase is the dish name.
                        for num,val in split_numbered(t):
                            val = re.sub(r"\s+", " ", val)
                            val = re.sub(r"\b\d+(?:\.\d+)?\s*(?:kcal|g)\b.*$", "", val, flags=re.I)
                            if num not in menu_number_to_name and val:
                                menu_number_to_name[num] = val
                        # same column, next few table rows carry ingredient groups and nutrition
                        for rr in range(r_idx+1, min(len(table), r_idx+6)):
                            if c_idx >= len(table[rr] or []): continue
                            ct = norm(table[rr][c_idx])
                            if not ct: continue
                            for num,val in split_numbered(ct):
                                if num in menu_number_to_name:
                                    ing_by_num.setdefault(num, [])
                                    for token in re.split(r"[\s　]+", val):
                                        token = norm(token)
                                        if token and token not in ing_by_num[num] and not re.fullmatch(r"[\d.]+", token):
                                            ing_by_num[num].append(token)
                            m = re.search(r"([\d.]+)\s*kcal.*?たんぱく質\s*([\d.]+)\s*g", ct, re.S)
                            if m:
                                nutrition = {"energy_kcal":float(m.group(1)),"protein_g":float(m.group(2))}
                        found = True
                        break
                if found: break
            if found: break
        if not found or not menu_number_to_name:
            raise RuntimeError("鹿児島市PDFで対象日の献立セルを正確に抽出できませんでした。")

        # Meal-level nutrition may appear outside extracted table cell; find nearest day block text as fallback only for nutrition, never for dish names.
        text = p.extract_text(x_tolerance=1, y_tolerance=2) or ""
        if nutrition["energy_kcal"] is None:
            # Nearby global values cannot be safely assigned, so leave unavailable rather than guess.
            pass

        # Planned produce origins at bottom of the same official page.
        origin_map = {}
        for table in tables:
            flat = [norm(c) for row in table or [] for c in (row or []) if norm(c)]
            if not any("産地" in x for x in flat): continue
            for row in table or []:
                vals = [norm(x) for x in (row or []) if norm(x)]
                if len(vals) < 2: continue
                for i in range(0, len(vals)-1, 2):
                    a,b = vals[i],vals[i+1]
                    if a and b and not re.search(r"種類|産地", a) and len(a) < 25:
                        origin_map[norm_key(a)] = b

        dishes = []
        for num,name in sorted(menu_number_to_name.items(), key=lambda x:"①②③④⑤⑥".index(x[0])):
            ingredients = []
            for ing in ing_by_num.get(num, []):
                ingredients.append({"name":ing,"amount":None,"unit":None,"origin":origin_map.get(norm_key(ing))})
            dishes.append({"name":name,"category":category_for(name),"ingredients":ingredients,"nutrition":{},"nutrition_scope":"料理別値は公式資料で未公表","number":num})
        return dishes, nutrition, origin_map


def kagoshima_menu(target: date, variant: str) -> dict:
    block = (variant or "A").upper()
    pdf_url = kagoshima_pdf_url(target, block)
    dishes, meal_nutrition, _ = kagoshima_parse_pdf(http_get(pdf_url).content, target)
    return {
        "city":"鹿児島市","variant":block+"ブロック","date":target.isoformat(),"dishes":dishes,
        "meal_nutrition":meal_nutrition,"monthly_nutrition":{},"source_url":pdf_url,"origin_source_url":pdf_url,
        "updated_at":datetime.now().isoformat(timespec="seconds")
    }


# ---------- Meal loading ----------

def load_meal(city_code: str, target: date, variant: str) -> dict:
    key = f"meal:{city_code}:{target.isoformat()}:{variant}"
    def do_load():
        if city_code == "kawasaki": return kawasaki_menu(target, variant or "elementary-B")
        if city_code == "mihara": return mihara_menu(target, variant or "east")
        if city_code == "kagoshima": return kagoshima_menu(target, variant or "A")
        raise RuntimeError("未対応の都市です。")
    try:
        return cached(key, do_load)
    except Exception:
        if os.getenv("ALLOW_DEMO_FALLBACK", "1") == "1":
            demo = DEMO.get((city_code, target.isoformat(), variant))
            if demo:
                return json.loads(json.dumps(demo, ensure_ascii=False))
        raise


# ---------- AI image generation ----------

def image_lock(key: str) -> threading.Lock:
    with IMAGE_LOCKS_GUARD:
        return IMAGE_LOCKS.setdefault(key, threading.Lock())


def safe_food_prompt(dish: dict, meal: dict) -> str:
    ingredients = [x.get("name") for x in dish.get("ingredients", []) if x.get("name")]
    ing_text = "、".join(ingredients[:18]) if ingredients else ""
    category = dish.get("category", "main")
    vessel = {
        "staple":"学校給食用の茶碗またはパン皿",
        "main":"学校給食用の白い主菜皿",
        "side":"学校給食用の小さな副菜皿",
        "soup":"学校給食用の汁椀",
        "milk":"日本の学校給食で使う小型の紙パック",
        "dessert":"学校給食用の小皿または透明カップ",
    }.get(category, "学校給食用の白い皿")
    extra = f" 主な公式食材情報: {ing_text}." if ing_text else ""
    return (
        f"Photorealistic Japanese school lunch food cutout for the exact menu item: 『{dish['name']}』. "
        f"Serve only this menu item in {vessel}. {extra} "
        "Make it look like a realistic Japanese public-school kyushoku portion, not restaurant luxury food. "
        "Use a slightly elevated 3/4 front view so the food is easy to recognize. "
        "Isolate the complete dish on a fully transparent background. Keep the entire plate, bowl, carton, or food fully inside the frame with at least 15 percent transparent padding on every side. "
        "Do not crop any edge. No tray, no table, no utensils, no hands, no decorative props, no extra side dishes, no labels or text. "
        "The visual must match the named dish; do not substitute a generic different food."
    )


def padded_png(raw: bytes, category: str) -> bytes:
    im = Image.open(io.BytesIO(raw)).convert("RGBA")
    alpha = im.getchannel("A")
    bbox = alpha.getbbox()
    if bbox:
        im = im.crop(bbox)
    canvas_size = 1200
    pad_ratio = 0.18 if category == "milk" else 0.14
    max_side = int(canvas_size * (1 - 2*pad_ratio))
    scale = min(max_side / max(im.width,1), max_side / max(im.height,1), 1.0 if max(im.size) <= max_side else 999)
    new_size = (max(1,int(im.width*scale)), max(1,int(im.height*scale)))
    im = im.resize(new_size, Image.Resampling.LANCZOS)
    canvas = Image.new("RGBA", (canvas_size, canvas_size), (255,255,255,0))
    x = (canvas_size - im.width)//2
    y = (canvas_size - im.height)//2
    canvas.alpha_composite(im, (x,y))
    out = io.BytesIO(); canvas.save(out, "PNG", optimize=True)
    return out.getvalue()


def placeholder_png(label: str) -> bytes:
    im = Image.new("RGBA", (900,900), (255,255,255,0))
    dr = ImageDraw.Draw(im)
    dr.ellipse((140,180,760,760), fill=(250,250,247,235), outline=(205,211,205,255), width=6)
    dr.rounded_rectangle((250,70,650,145), radius=30, fill=(244,246,242,245))
    # Avoid Japanese font dependency: simple neutral placeholder.
    dr.text((410,95), "AI", fill=(80,100,88,255), anchor="mm")
    out=io.BytesIO(); im.save(out,"PNG")
    return out.getvalue()


def image_signature(city_code: str, dish: dict) -> str:
    """Stable image key for reuse across days.

    Reuse is intentionally based on dish name + major ingredients, not date.
    If no ingredient details are available, city_code is included so similarly
    named dishes in different municipalities are not accidentally conflated.
    """
    name = norm_key(dish.get("name", ""))
    category = dish.get("category", "main")
    ingredients = [norm_key(x.get("name")) for x in dish.get("ingredients", []) if x.get("name")]
    ingredients = sorted(dict.fromkeys(ingredients))[:18]
    basis = {"name": name, "category": category, "ingredients": ingredients}
    if not ingredients:
        basis["city"] = city_code
    raw = json.dumps(basis, ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:28]


def generate_image(city_code: str, target: date, variant: str, dish_name: str) -> Path:
    meal = load_meal(city_code, target, variant)
    dish = next((d for d in meal.get("dishes",[]) if norm(d.get("name")) == norm(dish_name)), None)
    if not dish:
        raise RuntimeError("献立に存在しない料理名です。")

    # Cost saving: identical dish + ingredient signatures reuse one image across days.
    signature = image_signature(city_code, dish)
    path = GENERATED_DIR / f"{signature}.png"
    if path.exists() and path.stat().st_size > 1000:
        return path

    lock = image_lock(signature)
    with lock:
        if path.exists() and path.stat().st_size > 1000:
            return path
        key = os.getenv("OPENAI_API_KEY")
        if not key or OpenAI is None:
            placeholder = GENERATED_DIR / "_ai_not_configured.png"
            if not placeholder.exists():
                placeholder.write_bytes(placeholder_png(dish_name))
            return placeholder

        prompt = safe_food_prompt(dish, meal)
        client = OpenAI(api_key=key)
        result = client.images.generate(
            model=IMAGE_MODEL,
            prompt=prompt,
            size=IMAGE_SIZE,
            quality=IMAGE_QUALITY,
            background="transparent",
            output_format="png",
        )
        b64 = result.data[0].b64_json
        if not b64:
            raise RuntimeError("画像生成APIから画像データが返りませんでした。")
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(padded_png(base64.b64decode(b64), dish.get("category","main")))

        # Human-readable audit metadata; useful to see why an image was reused.
        meta_path = GENERATED_DIR / "image_index.json"
        try:
            meta = json.loads(meta_path.read_text(encoding="utf-8")) if meta_path.exists() else {}
        except Exception:
            meta = {}
        meta[signature] = {
            "dish": dish.get("name"),
            "category": dish.get("category"),
            "ingredients": [x.get("name") for x in dish.get("ingredients", []) if x.get("name")][:18],
            "first_generated_for": {"city": city_code, "date": target.isoformat(), "variant": variant},
            "model": IMAGE_MODEL,
            "updated_at": datetime.now(ZoneInfo("Asia/Tokyo")).isoformat(timespec="seconds"),
        }
        meta_path.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
        return path

