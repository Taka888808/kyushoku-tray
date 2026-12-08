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
from openpyxl.utils.datetime import from_excel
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
    """Parse municipal spreadsheet dates very defensively.

    Handles normal Excel dates, Excel serials, YYYYMMDD, Japanese era dates,
    month/day strings with weekdays, and day-only values such as ``8日``.
    """
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v

    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = float(v)
        # Excel serial date
        if 30000 <= n <= 80000:
            try:
                x = from_excel(n)
                return x.date() if isinstance(x, datetime) else x
            except Exception:
                pass
        # YYYYMMDD numeric
        ni = int(n)
        if 19000101 <= ni <= 29991231:
            try:
                return datetime.strptime(str(ni), "%Y%m%d").date()
            except Exception:
                pass
        # day only
        if 1 <= ni <= 31 and target_year and target_month:
            try:
                return date(target_year, target_month, ni)
            except ValueError:
                return None

    s = _jp_digits(norm(v))
    s = s.replace("（", "(").replace("）", ")")
    s = re.sub(r"\([^)]*[月火水木金土日][^)]*\)", "", s)

    # Reiwa year: 令和8年12月8日
    m = re.search(r"令和\s*(\d+)\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?", s)
    if m:
        try:
            return date(2018 + int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None

    # 2026/12/8, 2026-12-8, 2026年12月8日
    m = re.search(r"(\d{4})\s*[./年-]\s*(\d{1,2})\s*[./月-]\s*(\d{1,2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None

    # 12/8, 12月8日
    m = re.search(r"(\d{1,2})\s*[./月-]\s*(\d{1,2})\s*日?", s)
    if m and target_year:
        try:
            return date(target_year, int(m.group(1)), int(m.group(2)))
        except ValueError:
            return None

    # 20261208 string
    if re.fullmatch(r"\d{8}", s):
        try:
            return datetime.strptime(s, "%Y%m%d").date()
        except Exception:
            pass

    # 8 / 8日 / 8(火)
    m = re.fullmatch(r"\s*(\d{1,2})\s*日?\s*", s)
    if m and target_year and target_month:
        try:
            return date(target_year, target_month, int(m.group(1)))
        except ValueError:
            return None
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
    raw = http_get(xlsx_url).content
    wb = load_workbook(io.BytesIO(raw), data_only=True, read_only=False)
    code = variant.split("-")[-1].upper() if variant else "B"

    def sheet_score(ws):
        t = _jp_digits(norm(ws.title)).upper()
        score = 0
        if re.search(rf"(^|[^A-Z]){re.escape(code)}([^A-Z]|$)", t): score += 20
        if f"{code}地区" in t: score += 30
        if "小学校" in t: score += 5
        return score

    sheets = sorted(wb.worksheets, key=sheet_score, reverse=True)
    best = None

    for ws in sheets:
        rows = list(ws.iter_rows(values_only=True))
        cols = {}
        header_i = None
        # Headers may be split across two rows / contain newlines.
        for i, row in enumerate(rows[:100]):
            vals = [norm(v).replace(" ", "") for v in row]
            for j, v in enumerate(vals):
                if any(x in v for x in ["提供日", "提供年月日", "日付"]): cols.setdefault("date", j)
                if "献立名" in v or v == "献立": cols.setdefault("menu", j)
                if any(x in v for x in ["使用食材名", "食材名", "食品名"]): cols.setdefault("ingredient", j)
                if any(x in v for x in ["使用食材量", "使用量", "分量"]): cols.setdefault("amount", j)
                if "エネルギー" in v: cols.setdefault("energy", j)
                if "たんぱく質" in v or "タンパク質" in v: cols.setdefault("protein", j)
                if "地区" in v or "献立区分" in v: cols.setdefault("district", j)
            if "date" in cols and "menu" in cols:
                header_i = i
                break
        if header_i is None:
            continue

        dishes: dict[str, dict] = {}
        meal_energy = None
        meal_protein = None
        current_date = None
        current_menu = None
        current_district = None

        for row in rows[header_i + 1:]:
            # Propagate merged/blank cells downward.
            if cols.get("district") is not None and cols["district"] < len(row) and row[cols["district"]] not in (None, ""):
                current_district = norm(row[cols["district"]]).upper()
            if cols["date"] < len(row) and row[cols["date"]] not in (None, ""):
                current_date = parse_date_cell(row[cols["date"]], target.year, target.month)
            if cols["menu"] < len(row) and row[cols["menu"]] not in (None, ""):
                current_menu = norm(row[cols["menu"]])

            if current_date != target or not current_menu:
                continue
            if current_district:
                dk = _jp_digits(current_district).replace(" ", "")
                # Filter only when the sheet explicitly has a district/plan column.
                if re.search(r"[ABC]", dk) and code not in dk:
                    continue

            d = dishes.setdefault(current_menu, {
                "name": current_menu,
                "category": category_for(current_menu),
                "ingredients": [],
                "nutrition": {},
                "nutrition_scope": "料理別の栄養値は公式オープンデータでは献立全体値と区別できない場合があります"
            })

            if "ingredient" in cols and cols["ingredient"] < len(row):
                ing = norm(row[cols["ingredient"]])
                if ing:
                    amount = row[cols["amount"]] if "amount" in cols and cols["amount"] < len(row) else None
                    # Avoid duplicate ingredient rows created by merged-cell layouts.
                    sig = (ing, str(amount))
                    seen = {(x.get("name"), str(x.get("amount"))) for x in d["ingredients"]}
                    if sig not in seen:
                        d["ingredients"].append({
                            "name": ing,
                            "amount": amount,
                            "unit": "g" if isinstance(amount, (int, float)) else None,
                            "origin": None,
                        })

            if "energy" in cols and cols["energy"] < len(row) and row[cols["energy"]] not in (None, ""):
                try:
                    v = float(row[cols["energy"]])
                    if meal_energy is None: meal_energy = v
                except Exception:
                    pass
            if "protein" in cols and cols["protein"] < len(row) and row[cols["protein"]] not in (None, ""):
                try:
                    v = float(row[cols["protein"]])
                    if meal_protein is None: meal_protein = v
                except Exception:
                    pass

        if dishes:
            candidate = (sheet_score(ws), dishes, meal_energy, meal_protein)
            if best is None or candidate[0] > best[0]:
                best = candidate
            if sheet_score(ws) >= 20:
                break

    if not best:
        raise RuntimeError("川崎市の対象日の献立を抽出できませんでした。")

    _, dishes, meal_energy, meal_protein = best
    origins, origin_source = kawasaki_origin_map(target)
    for d in dishes.values():
        for ing in d["ingredients"]:
            ing["origin"] = origins.get(norm_key(ing["name"]))

    label = {"A":"小学校 A地区（川崎区・中原区）","B":"小学校 B地区（幸区・多摩区・麻生区）","C":"小学校 C地区（高津区・宮前区）"}.get(code, variant)
    return {
        "city":"川崎市", "variant":label, "date":target.isoformat(), "dishes":list(dishes.values()),
        "meal_nutrition":{"energy_kcal": meal_energy, "protein_g": meal_protein}, "monthly_nutrition":{},
        "source_url":xlsx_url, "origin_source_url":origin_source,
        "updated_at":datetime.now(ZoneInfo("Asia/Tokyo")).isoformat(timespec="seconds")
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

    def clean_name(x: str) -> str:
        x = _jp_digits(norm(x))
        x = re.sub(r"^\d{1,2}\s*", "", x)
        x = re.sub(r"\s+", " ", x).strip(" ・　")
        x = re.sub(r"エネルギー.*$", "", x).strip()
        return x

    with pdfplumber.open(io.BytesIO(data)) as pdf:
        p = pdf.pages[0]
        W, H = float(p.width), float(p.height)
        words = p.extract_words(x_tolerance=1, y_tolerance=2, keep_blank_chars=False)
        weekday = target.weekday()  # Mon=0 ... Fri=4

        # The official sheet is a five-column calendar. Find the target day in
        # the correct weekday column, not merely the first matching number.
        grid_left, grid_right = 0.045 * W, 0.955 * W
        cell_w = (grid_right - grid_left) / 5.0
        expected_x = grid_left + (weekday + 0.5) * cell_w
        candidates = []
        for w in words:
            t = _jp_digits(w.get("text", "")).strip()
            if t != str(target.day):
                continue
            cx = (float(w["x0"]) + float(w["x1"])) / 2
            # Day numbers live in the upper ~70% of the calendar grid.
            if float(w["top"]) > H * 0.72:
                continue
            if abs(cx - expected_x) > cell_w * 0.55:
                continue
            # Prefer larger type and proximity to weekday-column center.
            height = max(1.0, float(w.get("bottom", 0)) - float(w.get("top", 0)))
            score = abs(cx - expected_x) - height * 1.5
            candidates.append((score, w))
        if not candidates:
            raise MenuUnavailable("鹿児島市PDFに対象日の給食が見つかりません。")
        anchor = min(candidates, key=lambda x: x[0])[1]
        ax_top = float(anchor["top"])

        # Use fixed weekday column bounds; these match the printed five-column grid.
        x0 = grid_left + weekday * cell_w + 1
        x1 = grid_left + (weekday + 1) * cell_w - 1

        # The next same-weekday date marks the bottom of this week's cell.
        next_tops = []
        for w in words:
            t = _jp_digits(w.get("text", "")).strip()
            if not re.fullmatch(r"\d{1,2}", t):
                continue
            cx = (float(w["x0"]) + float(w["x1"])) / 2
            if abs(cx - expected_x) <= cell_w * 0.35 and float(w["top"]) > ax_top + 18:
                try:
                    n = int(t)
                except Exception:
                    continue
                if n > target.day:
                    next_tops.append(float(w["top"]))
        cell_bottom = min(next_tops) - 4 if next_tops else min(H * 0.79, ax_top + H * 0.20)
        if cell_bottom <= ax_top + 40:
            cell_bottom = min(H * 0.79, ax_top + H * 0.20)

        cell = p.crop((max(0, x0), max(0, ax_top - 5), min(W, x1), min(H, cell_bottom)))
        cwords = cell.extract_words(x_tolerance=1, y_tolerance=2, keep_blank_chars=False)

        # Group words into visual lines.  Menu names occupy the top part of the cell.
        line_groups = []
        for w in sorted(cwords, key=lambda z: (float(z["top"]), float(z["x0"]))):
            top = float(w["top"])
            if not line_groups or abs(line_groups[-1][0] - top) > 3.2:
                line_groups.append([top, [w]])
            else:
                line_groups[-1][1].append(w)
        lines = []
        for top, ws in line_groups:
            txt = " ".join(_jp_digits(str(w["text"])) for w in sorted(ws, key=lambda z: float(z["x0"])))
            lines.append((top, norm(txt)))

        # Extract menu numbers/names before the ingredient-category section begins.
        menu_map: dict[str, str] = {}
        last_num = None
        menu_limit = (cell_bottom - ax_top) * 0.34 + (ax_top - 5)
        for top, txt in lines:
            if top > menu_limit and len(menu_map) >= 2:
                break
            if re.search(r"おもに|体を|体の調子|エネルギーの|調味料", txt) and len(menu_map) >= 2:
                break
            matches = list(re.finditer(r"([①②③④⑤⑥])", txt))
            if matches:
                for i, m in enumerate(matches):
                    end = matches[i+1].start() if i + 1 < len(matches) else len(txt)
                    name = clean_name(txt[m.end():end])
                    if name:
                        num = m.group(1)
                        if num not in menu_map:
                            menu_map[num] = name
                        elif len(name) > len(menu_map[num]) and len(menu_map[num]) < 4:
                            menu_map[num] += name
                        last_num = num
            elif last_num and txt and not re.search(r"^\d{1,2}$|kcal|たんぱく質", txt, re.I):
                # wrapped dish name continuation, e.g. ③ ... / ちゅうかに
                if len(menu_map.get(last_num, "")) < 35 and len(txt) <= 24:
                    menu_map[last_num] = clean_name(menu_map[last_num] + txt)

        # If a line has two numbered dishes and wraps, remove obvious category prose.
        menu_map = {k: clean_name(v) for k, v in menu_map.items() if clean_name(v)}
        if len(menu_map) < 2:
            # Fallback: use text from the upper 45% of the cell and split by circled numbers.
            upper = p.crop((max(0, x0), max(0, ax_top - 5), min(W, x1), min(H, ax_top + (cell_bottom-ax_top)*0.45)))
            text = _jp_digits(upper.extract_text(x_tolerance=1, y_tolerance=2) or "")
            ms = list(re.finditer(r"([①②③④⑤⑥])", text))
            for i, m in enumerate(ms):
                end = ms[i+1].start() if i+1 < len(ms) else len(text)
                body = clean_name(text[m.end():end].split("\n")[0])
                if body and len(body) <= 40:
                    menu_map.setdefault(m.group(1), body)
        if len(menu_map) < 2:
            raise RuntimeError("鹿児島市PDFで対象日の献立名を抽出できませんでした。")

        # Nutrition is printed near the bottom of each day cell.
        cell_text = _jp_digits(cell.extract_text(x_tolerance=1, y_tolerance=2) or "")
        nutrition = {"energy_kcal": None, "protein_g": None}
        nm = re.search(r"(\d{3})\s*kcal\s*たんぱく質\s*([\d.]+)\s*g", cell_text, re.S | re.I)
        if not nm:
            nm = re.search(r"エネルギー\s*(\d{3}).{0,30}?たんぱく質\s*([\d.]+)", cell_text, re.S)
        if nm:
            nutrition = {"energy_kcal": float(nm.group(1)), "protein_g": float(nm.group(2))}

        # Collect official ingredient names associated with each circled menu number.
        ingredients_by_num = {n: [] for n in menu_map}
        for top, txt in lines:
            if top <= menu_limit:
                continue
            if "エネルギー" in txt and "kcal" in txt.lower():
                continue
            ms = list(re.finditer(r"([①②③④⑤⑥])", txt))
            for i, m in enumerate(ms):
                num = m.group(1)
                if num not in ingredients_by_num:
                    continue
                end = ms[i+1].start() if i+1 < len(ms) else len(txt)
                body = norm(txt[m.end():end])
                body = re.sub(r"^(おもに|調味料)\s*", "", body)
                if not body or len(body) > 120:
                    continue
                # Keep official ingredient phrases; amounts are not published in this sheet.
                for token in re.split(r"[　\s]+", body):
                    token = token.strip("、,・()（）")
                    if token and len(token) <= 30 and not re.fullmatch(r"\d+(?:\.\d+)?", token):
                        if token not in ingredients_by_num[num]:
                            ingredients_by_num[num].append(token)

        dishes = []
        for num in sorted(menu_map, key=lambda x: circled.index(x)):
            name = menu_map[num]
            ingredients = [{"name": x, "amount": None, "unit": None, "origin": None} for x in ingredients_by_num.get(num, [])[:30]]
            dishes.append({
                "name": name,
                "category": category_for(name),
                "ingredients": ingredients,
                "nutrition": {},
                "nutrition_scope": "料理別の栄養値は公式資料で未公表",
                "number": num,
            })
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



# ---------- Robust PDF-first overrides (v4) ----------

def _day_cell(page, target: date, grid_left: float, grid_right: float, grid_top: float, grid_bottom: float):
    """Crop the calendar cell for target day using weekday column + large day-number anchor."""
    if target.weekday() >= 5:
        raise MenuUnavailable("土日で給食はありません。")
    W, H = float(page.width), float(page.height)
    x0 = W * grid_left + (W * (grid_right-grid_left) / 5.0) * target.weekday()
    x1 = W * grid_left + (W * (grid_right-grid_left) / 5.0) * (target.weekday()+1)
    words = page.extract_words(x_tolerance=1, y_tolerance=2, keep_blank_chars=False)
    cands=[]
    for w in words:
        t=_jp_digits(str(w.get('text',''))).strip()
        if t != str(target.day):
            continue
        cx=(float(w['x0'])+float(w['x1']))/2
        top=float(w['top'])
        if not (x0 <= cx <= x1):
            continue
        if not (H*grid_top <= top <= H*grid_bottom):
            continue
        h=max(1.0,float(w.get('bottom',top))-top)
        cands.append((h,top,w))
    if not cands:
        raise MenuUnavailable("公式PDFに対象日の給食が見つかりません。")
    maxh=max(x[0] for x in cands)
    big=[x for x in cands if x[0] >= maxh*0.72]
    _,anchor_top,anchor=max(big,key=lambda x:(x[0],-x[1]))

    # Prefer the date exactly one week later in the same weekday column as lower boundary.
    next_day=target.day+7
    next_tops=[]
    for w in words:
        t=_jp_digits(str(w.get('text',''))).strip()
        if t != str(next_day):
            continue
        cx=(float(w['x0'])+float(w['x1']))/2
        top=float(w['top'])
        h=max(1.0,float(w.get('bottom',top))-top)
        if x0 <= cx <= x1 and top > anchor_top+12 and h >= maxh*0.60:
            next_tops.append(top)
    if next_tops:
        y1=min(next_tops)-2
    else:
        # Estimate one calendar row.  Works for the final school week too.
        y1=min(H*grid_bottom, anchor_top + H*(grid_bottom-grid_top)/4.15)
    y0=max(H*grid_top, anchor_top-4)
    if y1 <= y0+25:
        y1=min(H*grid_bottom, y0 + H*(grid_bottom-grid_top)/4.15)
    return page.crop((max(0,x0+1), max(0,y0), min(W,x1-1), min(H,y1)))


def _parse_amount_line(line: str):
    s=norm(line)
    m=re.match(r"^(.+?)\s+([0-9]+(?:\.[0-9]+)?|適量)$", s)
    if not m:
        return s, None, None
    name=norm(m.group(1)); val=m.group(2)
    if val == '適量':
        return name, '適量', None
    try:
        return name, float(val), 'g'
    except Exception:
        return name, val, None


def kawasaki_pdf_url(target: date, variant: str) -> str:
    code=(variant.split('-')[-1] if variant else 'B').upper()
    page=http_get(SOURCES['kawasaki_menu_page'])
    soup=BeautifulSoup(page.content,'html.parser')
    wanted={'A':'A地区','B':'B地区','C':'C地区'}.get(code, code+'地区')
    # Current official page always lists the current month's A/B/C PDFs together.
    for a in soup.find_all('a', href=True):
        txt=norm(a.get_text(' ',strip=True))
        href=str(a.get('href') or '')
        if txt.startswith(wanted) and '.pdf' in href.lower():
            return urljoin(page.url, href)
    raise RuntimeError('川崎市の当月PDFが見つかりません。')


_kawasaki_xlsx_fallback = globals().get('kawasaki_menu')

def kawasaki_menu(target: date, variant: str) -> dict:
    code=(variant.split('-')[-1] if variant else 'B').upper()
    pdf_url=kawasaki_pdf_url(target, variant)
    raw=http_get(pdf_url).content
    with pdfplumber.open(io.BytesIO(raw)) as pdf:
        page=pdf.pages[0]
        # Kawasaki elementary PDFs: five weekday columns, school-lunch calendar occupies upper ~82%.
        cell=_day_cell(page,target,0.028,0.963,0.030,0.825)
        txt=cell.extract_text(x_tolerance=1,y_tolerance=2) or ''

    nutrition={'energy_kcal':None,'protein_g':None}
    nm=re.search(r"エネルギー\s*([0-9]{3,4})\s*kcal\s*たんぱく質\s*([0-9.]+)\s*g", _jp_digits(txt), re.S|re.I)
    if nm:
        nutrition={'energy_kcal':float(nm.group(1)),'protein_g':float(nm.group(2))}

    dishes=[]
    # Detailed Kawasaki PDF marks each prepared dish with ● and lists ingredient amounts below it.
    chunks=re.split(r"●", txt)
    for chunk in chunks[1:]:
        lines=[norm(x) for x in chunk.splitlines() if norm(x)]
        if not lines: continue
        name=lines[0]
        name=re.sub(r"\s+",'',name)
        if not name or 'エネルギー' in name: continue
        ingredients=[]
        for ln in lines[1:]:
            if 'エネルギー' in ln or 'たんぱく質' in ln: break
            if re.fullmatch(r"\d{1,2}|[（(]?[月火水木金土日][）)]?", _jp_digits(ln)): continue
            ing,amount,unit=_parse_amount_line(ln)
            if ing and len(ing) <= 40:
                ingredients.append({'name':ing,'amount':amount,'unit':unit,'origin':None})
        dishes.append({'name':name,'category':category_for(name),'ingredients':ingredients,'nutrition':{},'nutrition_scope':'料理別の栄養値は未公表'})

    # Milk is printed in the menu title rather than as a ● recipe block.
    if re.search(r"ぎゅうにゅう|牛乳", txt) and not any(d['category']=='milk' for d in dishes):
        dishes.append({'name':'牛乳','category':'milk','ingredients':[{'name':'牛乳','amount':None,'unit':None,'origin':None}], 'nutrition':{}, 'nutrition_scope':'料理別の栄養値は未公表'})
    if len(dishes) < 2:
        # Fall back to the XLSX parser if PDF layout changes.
        return globals()['_kawasaki_xlsx_fallback'](target,variant)

    origins,origin_source=kawasaki_origin_map(target)
    for d in dishes:
        for ing in d.get('ingredients',[]):
            ing['origin']=origins.get(norm_key(ing['name']))
    label={'A':'小学校 A地区（川崎区・中原区）','B':'小学校 B地区（幸区・多摩区・麻生区）','C':'小学校 C地区（高津区・宮前区）'}.get(code,variant)
    return {'city':'川崎市','variant':label,'date':target.isoformat(),'dishes':dishes,'meal_nutrition':nutrition,'monthly_nutrition':{},'source_url':pdf_url,'origin_source_url':origin_source,'updated_at':datetime.now(ZoneInfo('Asia/Tokyo')).isoformat(timespec='seconds')}



def _kagoshima_clean_menu_piece(s: str) -> str:
    s=_jp_digits(norm(s))
    s=re.sub(r"^\d{1,2}\s*",'',s)
    s=re.sub(r"(おもに|エネルギー|調味料).*$",'',s).strip(' ・　')
    return s


def kagoshima_parse_pdf(data: bytes, target: date) -> tuple[list[dict], dict, dict[str,str]]:
    if target.weekday() >= 5:
        raise MenuUnavailable('土日で給食はありません。')
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        page=pdf.pages[0]
        # Kagoshima calendar grid is the upper ~70% of the page.
        cell=_day_cell(page,target,0.047,0.955,0.075,0.710)
        Hc=float(cell.height)
        upper=cell.crop((0,0,float(cell.width),Hc*0.34))
        utext=_jp_digits(upper.extract_text(x_tolerance=1,y_tolerance=2) or '')
        uflat=re.sub(r"\s+",' ',utext)

        menu_map={}
        marks=list(re.finditer(r"([①②③④⑤⑥])", uflat))
        for i,m in enumerate(marks):
            num=m.group(1)
            if num in menu_map: continue
            end=marks[i+1].start() if i+1 < len(marks) else len(uflat)
            piece=_kagoshima_clean_menu_piece(uflat[m.end():end])
            # Keep only the short menu-name prefix; ingredient prose starts later.
            piece=re.split(r"\s{2,}|①|②|③|④|⑤|⑥",piece)[0].strip()
            if piece and len(piece)<=45:
                menu_map[num]=piece

        # If text order is odd, inspect visual lines in upper region.
        if len(menu_map)<2:
            words=upper.extract_words(x_tolerance=1,y_tolerance=2,keep_blank_chars=False)
            lines=[]
            for w in sorted(words,key=lambda z:(float(z['top']),float(z['x0']))):
                top=float(w['top'])
                if not lines or abs(lines[-1][0]-top)>3:
                    lines.append([top,[w]])
                else:
                    lines[-1][1].append(w)
            joined=' '.join(' '.join(_jp_digits(str(w['text'])) for w in sorted(ws,key=lambda z:float(z['x0']))) for _,ws in lines)
            ms=list(re.finditer(r"([①②③④⑤⑥])",joined))
            for i,m in enumerate(ms):
                num=m.group(1)
                if num in menu_map: continue
                end=ms[i+1].start() if i+1<len(ms) else len(joined)
                piece=_kagoshima_clean_menu_piece(joined[m.end():end])
                if piece and len(piece)<=45:
                    menu_map[num]=piece

        if not any('ぎゅうにゅう' in v or '牛乳' in v for v in menu_map.values()):
            menu_map.setdefault('①','牛乳')
        if len(menu_map)<2:
            raise RuntimeError('鹿児島市PDFで対象日の献立名を抽出できませんでした。')

        full=_jp_digits(cell.extract_text(x_tolerance=1,y_tolerance=2) or '')
        nutrition={'energy_kcal':None,'protein_g':None}
        nm=re.search(r"([0-9]{3,4})\s*kcal.{0,35}?たんぱく質\s*([0-9.]+)\s*g",full,re.S|re.I)
        if nm:
            nutrition={'energy_kcal':float(nm.group(1)),'protein_g':float(nm.group(2))}

        # Best-effort ingredient association from lower text by circled number.
        ingredients_by_num={k:[] for k in menu_map}
        for ln in [norm(x) for x in full.splitlines() if norm(x)]:
            ms=list(re.finditer(r"([①②③④⑤⑥])",ln))
            for i,m in enumerate(ms):
                num=m.group(1)
                if num not in ingredients_by_num: continue
                end=ms[i+1].start() if i+1<len(ms) else len(ln)
                body=norm(ln[m.end():end])
                if not body or body==menu_map.get(num): continue
                for token in re.split(r"[　\s]+",body):
                    token=token.strip('、,・()（）')
                    if token and len(token)<=30 and not re.fullmatch(r"\d+(?:\.\d+)?|kcal|g",token,re.I):
                        if token not in ingredients_by_num[num] and token not in menu_map.get(num,''):
                            ingredients_by_num[num].append(token)

        circled='①②③④⑤⑥'
        dishes=[]
        for num in sorted(menu_map,key=lambda x:circled.index(x)):
            name=menu_map[num]
            dishes.append({'name':name,'category':category_for(name),'ingredients':[{'name':x,'amount':None,'unit':None,'origin':None} for x in ingredients_by_num.get(num,[])[:24]],'nutrition':{},'nutrition_scope':'料理別の栄養値は公式資料で未公表','number':num})
        return dishes,nutrition,{}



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

