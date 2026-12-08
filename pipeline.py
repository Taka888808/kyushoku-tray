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


class MenuUnavailable(RuntimeError):
    """No school lunch / not yet published by the municipality."""
    pass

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
    ctype = (r.headers.get("content-type") or "").lower()
    if "text/" in ctype or "html" in ctype:
        if not r.encoding or r.encoding.lower() in {"iso-8859-1", "latin-1"}:
            r.encoding = r.apparent_encoding or "utf-8"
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
    soup = BeautifulSoup(page.content, "html.parser")
    label = f"令和{reiwa_year(target.year)}年{target.month}月"
    expected = f"R{reiwa_year(target.year)}{target.month:02d}syou.xlsx"

    for a in soup.find_all("a", href=True):
        href = str(a.get("href") or "")
        if expected.lower() in href.lower():
            return urljoin(page.url, href)

    for a in soup.find_all("a", href=True):
        txt = norm(a.get_text(" ", strip=True)).replace("\u200b", "")
        href = str(a.get("href") or "")
        if label in txt and href.lower().endswith(".xlsx"):
            return urljoin(page.url, href)

    direct = urljoin(page.url, f"/880/cmsfiles/contents/0000087/87526/{expected}")
    try:
        r = http_get(direct)
        if r.content[:2] == b"PK":
            return direct
    except Exception:
        pass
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
    month_token = f"令和{reiwa_year(target.year)}年{target.month}月"
    for base in [SOURCES.get("mihara_education"), SOURCES.get("mihara")]:
        if not base:
            continue
        try:
            page = http_get(base)
            soup = BeautifulSoup(page.content, "html.parser")
            for a in soup.find_all("a", href=True):
                txt = norm(_jp_digits(a.get_text(" ", strip=True))).replace("\u200b", "").replace("\ufeff", "")
                if month_token in txt and "今日の給食" in txt:
                    return urljoin(page.url, a["href"])
        except Exception:
            continue
    if target.year == 2026 and target.month == 12:
        return "https://www.city.mihara.hiroshima.jp/site/kyouiku/161823.html"
    raise RuntimeError("三原市の当月『今日の給食』ページが見つかりません。")


def _jp_digits(s: str) -> str:
    return str(s).translate(str.maketrans("０１２３４５６７８９", "0123456789"))


def mihara_parse_today_page(page_url: str, target: date) -> list[str]:
    if target.weekday() >= 5:
        raise MenuUnavailable("土日で給食はありません。")
    page = http_get(page_url)
    soup = BeautifulSoup(page.content, "html.parser")
    heading = None
    for h in soup.find_all(["h2", "h3", "h4"]):
        txt = norm(_jp_digits(h.get_text(" ", strip=True))).replace("\u200b", "")
        if re.search(rf"{target.month}\s*月\s*{target.day}\s*日", txt):
            heading = h
            break
    if not heading:
        raise MenuUnavailable("三原市は対象日の『今日の給食』をまだ公開していません。")

    for nxt in heading.find_all_next():
        if nxt is heading:
            continue
        if getattr(nxt, "name", None) in {"h2", "h3", "h4"}:
            txt = norm(_jp_digits(nxt.get_text(" ", strip=True)))
            if re.search(r"\d{1,2}\s*月\s*\d{1,2}\s*日", txt):
                break
        if getattr(nxt, "name", None) != "p":
            continue
        txt = norm(nxt.get_text(" ", strip=True))
        if not txt or "ただ今ご覧頂けません" in txt:
            continue
        if "、" in txt or "," in txt or "，" in txt:
            items = [norm(x) for x in re.split(r"[、,，]", txt) if norm(x)]
            items = [x for x in items if len(x) <= 50 and not re.search(r"お問い合わせ|更新日|記事ID", x)]
            if items:
                return items
    raise RuntimeError("三原市の対象日の献立名を抽出できませんでした。")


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
    page = http_get(SOURCES["kagoshima"])
    soup = BeautifulSoup(page.content, "html.parser")
    block = block.upper()
    month_token = f"令和{reiwa_year(target.year)}年{target.month}月分予定献立"
    active_month = None
    for node in soup.find_all(["h2", "h3", "h4", "p", "div", "a"]):
        txt = norm(_jp_digits(node.get_text(" ", strip=True))).replace("\u200b", "")
        m = re.search(r"令和(\d+)年(\d+)月分予定献立", txt)
        if m:
            active_month = f"令和{int(m.group(1))}年{int(m.group(2))}月分予定献立"
        if node.name == "a" and node.get("href") and active_month == month_token and f"{block}ブロック献立" in txt:
            return urljoin(page.url, node["href"])
    direct = urljoin(page.url, f"documents/{target.month}{block.lower()}.pdf")
    try:
        r = http_get(direct)
        if r.content[:4] == b"%PDF":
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
    if target.weekday() >= 5:
        raise MenuUnavailable("土日で給食はありません。")
    circled = "①②③④⑤⑥"
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        p = pdf.pages[0]
        words = p.extract_words(x_tolerance=1, y_tolerance=2, keep_blank_chars=False)
        W, H = float(p.width), float(p.height)
        weekday = target.weekday()
        grid_left, grid_right = 0.045 * W, 0.955 * W
        cell_w = (grid_right - grid_left) / 5.0
        expected_x = grid_left + (weekday + 0.5) * cell_w
        day_candidates = []
        for w in words:
            t = _jp_digits(w.get("text", "")).strip()
            if t == str(target.day) and float(w.get("top", H)) < H * 0.72:
                cx = (float(w["x0"]) + float(w["x1"])) / 2
                score = abs(cx - expected_x) + 0.03 * float(w["top"])
                day_candidates.append((score, w))
        if not day_candidates:
            raise MenuUnavailable("鹿児島市PDFに対象日の給食が見つかりません。")
        anchor = min(day_candidates, key=lambda x: x[0])[1]

        x0 = grid_left + weekday * cell_w
        x1 = x0 + cell_w
        y0 = max(0.0, float(anchor["top"]) - 6.0)
        sep_candidates = []
        for ln in getattr(p, "lines", []) or []:
            lx0, lx1 = float(ln.get("x0", 0)), float(ln.get("x1", 0))
            top = float(ln.get("top", ln.get("y0", 0)))
            if top <= float(anchor["top"]) + 8 or top >= float(anchor["top"]) + H * 0.16:
                continue
            if min(lx0, lx1) <= x0 + 10 and max(lx0, lx1) >= x1 - 10:
                sep_candidates.append(top)
        menu_bottom = min(sep_candidates) if sep_candidates else min(H, y0 + H * 0.115)
        menu_crop = p.crop((max(0,x0+2), y0, min(W,x1-2), menu_bottom))
        menu_text = _jp_digits(menu_crop.extract_text(x_tolerance=1, y_tolerance=2, layout=True) or "")
        if sum(menu_text.count(c) for c in circled) < 2:
            menu_crop = p.crop((max(0,x0+2), y0, min(W,x1-2), min(H, y0 + H * 0.15)))
            menu_text = _jp_digits(menu_crop.extract_text(x_tolerance=1, y_tolerance=2, layout=True) or "")

        parts = []
        matches = list(re.finditer(r"([①②③④⑤⑥])", menu_text))
        for i, m in enumerate(matches):
            end = matches[i+1].start() if i+1 < len(matches) else len(menu_text)
            body = re.sub(r"\s+", " ", menu_text[m.end():end]).strip(" ・　")
            body = re.sub(r"\b\d{3}\s*kcal.*$", "", body, flags=re.I).strip()
            if body and len(body) <= 60:
                parts.append((m.group(1), body))
        menu_number_to_name = {}
        for num, name in parts:
            if num not in menu_number_to_name and name:
                menu_number_to_name[num] = name
        if len(menu_number_to_name) < 2:
            raise RuntimeError("鹿児島市PDFで対象日の献立名を抽出できませんでした。")

        same_col_next = []
        ax = (float(anchor["x0"]) + float(anchor["x1"])) / 2
        for w in words:
            t = _jp_digits(w.get("text", "")).strip()
            if not re.fullmatch(r"\d{1,2}", t):
                continue
            cx = (float(w["x0"]) + float(w["x1"])) / 2
            if abs(cx - ax) < cell_w * 0.22 and float(w["top"]) > float(anchor["top"]) + 20:
                same_col_next.append(float(w["top"]))
        cell_bottom = min(same_col_next) - 4 if same_col_next else min(H * 0.76, y0 + H * 0.19)
        cell_text = p.crop((max(0,x0+2), y0, min(W,x1-2), max(menu_bottom+10, cell_bottom))).extract_text(x_tolerance=1, y_tolerance=2, layout=True) or ""
        nutrition = {"energy_kcal": None, "protein_g": None}
        nm = re.search(r"(\d{3})\s*kcal\s*たんぱく質\s*([\d.]+)\s*g", _jp_digits(cell_text), re.S)
        if nm:
            nutrition = {"energy_kcal": float(nm.group(1)), "protein_g": float(nm.group(2))}

        dishes = []
        for num in sorted(menu_number_to_name, key=lambda x: circled.index(x)):
            name = menu_number_to_name[num]
            dishes.append({"name": name, "category": category_for(name), "ingredients": [], "nutrition": {}, "nutrition_scope": "料理別の栄養値は公式資料で未公表", "number": num})
        return dishes, nutrition, {}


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

