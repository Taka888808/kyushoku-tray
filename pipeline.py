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


def parse_date_cell(v, target_year: int | None = None):
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    s = norm(v)
    m = re.search(r"(?:(\d{4})[./年-])?(\d{1,2})[./月-](\d{1,2})", s)
    if m:
        y = int(m.group(1) or target_year or date.today().year)
        return date(y, int(m.group(2)), int(m.group(3)))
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
                current_date = parse_date_cell(row[cols["date"]], target.year)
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

def mihara_month_page(target: date) -> str:
    page = http_get(SOURCES["mihara"])
    soup = BeautifulSoup(page.text, "html.parser")
    label = f"令和{reiwa_year(target.year)}年{target.month}月"
    for a in soup.find_all("a", href=True):
        txt = norm(a.get_text(" ", strip=True))
        if label in txt and "給食献立表" in txt:
            return urljoin(page.url, a["href"])
    raise RuntimeError("三原市の当月献立ページが見つかりません。")


def group_words_by_line(words, tolerance=3):
    lines = []
    for w in sorted(words, key=lambda x:(x["top"], x["x0"])):
        placed = False
        for line in lines:
            if abs(line[0]["top"] - w["top"]) <= tolerance:
                line.append(w); placed = True; break
        if not placed: lines.append([w])
    return [" ".join(x["text"] for x in sorted(line,key=lambda y:y["x0"])) for line in lines]


def mihara_parse_pdf(data: bytes, target: date) -> tuple[list[str], list[str], dict, dict]:
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        page = pdf.pages[0]
        W, H = page.width, page.height
        words = page.extract_words(x_tolerance=1, y_tolerance=2, keep_blank_chars=False)
        dates = []
        for w in words:
            t = re.sub(r"\D", "", w["text"])
            if t and 1 <= int(t) <= 31 and w["x0"] < W*0.085:
                dates.append((int(t), w["top"]))
        tops = sorted(dates, key=lambda x:x[1])
        match = next((x for x in tops if x[0] == target.day), None)
        if not match:
            raise RuntimeError("三原市PDFで対象日を見つけられませんでした。")
        top = match[1] - 3
        next_top = min([y for d,y in tops if y > match[1] + 5], default=H*0.82)
        bottom = next_top - 2
        row_words = [w for w in words if top <= w["top"] < bottom]

        menu_words = [w for w in row_words if W*0.085 < w["x0"] < W*0.40]
        menu_lines = [norm(x) for x in group_words_by_line(menu_words, 2.5)]
        menu_lines = [x for x in menu_lines if x and not re.fullmatch(r"[\d.]+", x)]
        # Remove line fragments that are only labels/icons; keep dish text.
        menu = []
        for line in menu_lines:
            line = re.sub(r"^\d+\s*", "", line)
            if line and line not in menu and not re.search(r"エネルギー|たんぱく質", line):
                menu.append(line)

        ingredient_words = [w for w in row_words if w["x0"] >= W*0.50]
        ingredient_text = " ".join(group_words_by_line(ingredient_words, 2.5))
        tokens = [norm(x) for x in re.split(r"[\s　]+", ingredient_text) if norm(x)]
        blacklist = {"あか","みどり","き","血","や肉に","なる","体","の調子を","ととのえる","エネルギーの","もとになる"}
        ingredients = []
        for t in tokens:
            if t in blacklist or re.fullmatch(r"[\d.]+", t): continue
            if len(t) <= 25 and t not in ingredients:
                ingredients.append(t)

        nums = []
        for w in row_words:
            if W*0.39 <= w["x0"] < W*0.50:
                s = w["text"].replace(",","")
                if re.fullmatch(r"\d+(?:\.\d+)?", s):
                    nums.append(float(s))
        energy = next((x for x in nums if x >= 300), None)
        protein = next((x for x in nums if 5 <= x < 100 and x != energy), None)

        # infer missing standard items from ingredients
        if not any(re.search(r"牛乳|ぎゅうにゅう", m) for m in menu): menu.append("牛乳")
        if not any(category_for(m) == "staple" for m in menu):
            if any(re.search(r"コッペパン|パン", x) for x in ingredients): menu.insert(0, "コッペパン")
            elif any(re.search(r"こめ|米", x) for x in ingredients): menu.insert(0, "ごはん")

        full_text = page.extract_text(x_tolerance=1, y_tolerance=2) or ""
        monthly = {}
        patterns = {
            "energy_kcal": r"エネルギー\s*kcal\s*([\d.]+)", "protein_g": r"たんぱく質\s*g\s*([\d.]+)",
            "fat_g": r"脂質\s*g\s*([\d.]+)", "calcium_mg": r"カルシウム\s*mg\s*([\d.]+)",
            "magnesium_mg": r"マグネシウム\s*mg\s*([\d.]+)", "iron_mg": r"鉄\s*mg\s*([\d.]+)",
            "zinc_mg": r"亜鉛\s*mg\s*([\d.]+)", "fiber_g": r"食物繊維\s*総量\s*g\s*([\d.]+)",
            "vitamin_a_ug": r"レチノール当量\s*μg\s*([\d.]+)", "vitamin_b1_mg": r"ビタミン\s*B1\s*mg\s*([\d.]+)",
            "vitamin_b2_mg": r"ビタミン\s*B2\s*mg\s*([\d.]+)", "vitamin_c_mg": r"ビタミン\s*C\s*mg\s*([\d.]+)",
            "salt_g": r"食塩\s*相当量g\s*([\d.]+)"
        }
        for k,p in patterns.items():
            m = re.search(p, full_text, re.I)
            if m:
                try: monthly[k] = float(m.group(1))
                except Exception: pass
        # Mihara PDF text order can interleave the bottom nutrition table.
        # Recover the standard 4x4 monthly-average matrix conservatively when labels are present.
        if "今月の栄養価" in full_text:
            lines0 = [norm(x) for x in full_text.splitlines()[:20]]
            if len(lines0) >= 5:
                nums_by_line = []
                for line in lines0:
                    vals = [float(x) for x in re.findall(r"(?<!\d)(\d+(?:\.\d+)?)(?!\d)", line)]
                    nums_by_line.append(vals)
                try:
                    # Typical official layout: row1 energy / Mg / VitA; row2 protein / Fe / B1;
                    # row3 fat / Zn / B2; row4 Ca / fibre / VitC / salt.
                    r1 = next(v for line,v in zip(lines0,nums_by_line) if "エネルギー" in line and len(v)>=3)
                    r2 = next(v for line,v in zip(lines0,nums_by_line) if "たんぱく質" in line and len(v)>=3)
                    r3 = next(v for line,v in zip(lines0,nums_by_line) if "脂質" in line and len(v)>=3)
                    r4 = next(v for line,v in zip(lines0,nums_by_line) if ("カルシウム" in line or "ｶﾙｼｳﾑ" in line) and len(v)>=4)
                    monthly.setdefault("energy_kcal", r1[0]); monthly.setdefault("magnesium_mg", r1[1]); monthly.setdefault("vitamin_a_ug", r1[2])
                    monthly.setdefault("protein_g", r2[0]); monthly.setdefault("iron_mg", r2[1]); monthly.setdefault("vitamin_b1_mg", r2[2])
                    monthly.setdefault("fat_g", r3[0]); monthly.setdefault("zinc_mg", r3[1]); monthly.setdefault("vitamin_b2_mg", r3[2])
                    monthly.setdefault("calcium_mg", r4[0]); monthly.setdefault("fiber_g", r4[1]); monthly.setdefault("vitamin_c_mg", r4[2]); monthly.setdefault("salt_g", r4[3])
                except Exception:
                    pass
        return menu, ingredients, {"energy_kcal":energy,"protein_g":protein}, monthly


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
    page_url = mihara_month_page(target)
    page = http_get(page_url)
    soup = BeautifulSoup(page.text, "html.parser")
    center_map = {"east":"東部共同調理場","west":"西部共同調理場","north":"北部共同調理場"}
    center = center_map.get(variant, "東部共同調理場")
    link = next((a for a in soup.find_all("a", href=True) if center in norm(a.get_text(" ", strip=True)) and "小学校" in norm(a.get_text(" ", strip=True)) and ".pdf" in a["href"].lower()), None)
    if not link: raise RuntimeError("三原市の対象調理場の小学校献立PDFが見つかりません。")
    pdf_url = urljoin(page.url, link["href"])
    menu_names, meal_ingredients, meal_nutrition, monthly = mihara_parse_pdf(http_get(pdf_url).content, target)
    origins, origin_source = mihara_origin_map(target)
    dishes = []
    for name in menu_names:
        # Mihara's public table does not map each ingredient to each dish, so do not fabricate.
        dishes.append({"name":name,"category":category_for(name),"ingredients":[],"nutrition":{},"nutrition_scope":"料理別値は公式資料で未公表"})
    meal_ingredient_rows = [{"name":x,"amount":None,"unit":None,"origin":origins.get(norm_key(x))} for x in meal_ingredients]
    return {
        "city":"三原市","variant":center+"・小学校","date":target.isoformat(),"dishes":dishes,
        "meal_ingredients":meal_ingredient_rows,"meal_nutrition":meal_nutrition,"monthly_nutrition":monthly,
        "source_url":pdf_url,"origin_source_url":origin_source,"updated_at":datetime.now().isoformat(timespec="seconds")
    }


# ---------- Kagoshima ----------

def kagoshima_pdf_url(target: date, block: str) -> str:
    page = http_get(SOURCES["kagoshima"])
    soup = BeautifulSoup(page.text, "html.parser")
    heading = f"令和{reiwa_year(target.year)}年{target.month}月分予定献立"
    marker = next((t.parent for t in soup.find_all(string=True) if heading in norm(t)), None)
    if marker:
        for a in marker.find_all_next("a", href=True):
            txt = norm(a.get_text(" ", strip=True))
            if f"{block.upper()}ブロック献立" in txt:
                return urljoin(page.url, a["href"])
            if "月分予定献立" in txt and heading not in txt:
                break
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

