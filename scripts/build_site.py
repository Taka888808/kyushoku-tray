from __future__ import annotations

import argparse
import json
import os
import sys
from datetime import date, datetime
from pathlib import Path
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parents[1]
os.environ.setdefault("GENERATED_DIR", str(ROOT / "site" / "images" / "dishes"))
sys.path.insert(0, str(ROOT))

import pipeline  # noqa: E402

TARGETS = {
    "kawasaki": ["elementary-A", "elementary-B", "elementary-C"],
    "mihara": ["east"],
    "kagoshima": ["A", "B", "C", "D", "E"],
}


def image_rel(path: Path) -> str:
    try:
        rel = path.resolve().relative_to((ROOT / "site").resolve())
    except Exception:
        rel = Path("images/dishes") / path.name
    return rel.as_posix()


def build_one(city: str, variant: str, target: date) -> dict:
    meal = pipeline.load_meal(city, target, variant)
    meal = json.loads(json.dumps(meal, ensure_ascii=False, default=str))
    for dish in meal.get("dishes", []):
        path = pipeline.generate_image(city, target, variant, dish["name"])
        dish["image_url"] = image_rel(path)
    meal["ok"] = True
    meal["city_code"] = city
    meal["variant_code"] = variant
    meal["built_at"] = datetime.now(ZoneInfo("Asia/Tokyo")).isoformat(timespec="seconds")
    return meal


def write_json(path: Path, obj: dict):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2, default=str), encoding="utf-8")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--date", help="YYYY-MM-DD; default is today in Asia/Tokyo")
    parser.add_argument("--no-images", action="store_true", help="Fetch menus without generating new AI images")
    args = parser.parse_args()

    target = date.fromisoformat(args.date) if args.date else datetime.now(ZoneInfo("Asia/Tokyo")).date()
    data_root = ROOT / "site" / "data" / target.isoformat()
    data_root.mkdir(parents=True, exist_ok=True)

    errors = []
    succeeded = 0
    for city, variants in TARGETS.items():
        for variant in variants:
            print(f"BUILD {city}/{variant} {target}", flush=True)
            out_path = data_root / city / f"{variant}.json"
            try:
                if args.no_images:
                    meal = pipeline.load_meal(city, target, variant)
                    meal = json.loads(json.dumps(meal, ensure_ascii=False, default=str))
                    for dish in meal.get("dishes", []):
                        signature = pipeline.image_signature(city, dish)
                        img = ROOT / "site" / "images" / "dishes" / f"{signature}.png"
                        dish["image_url"] = image_rel(img) if img.exists() else ""
                    meal.update({"ok": True, "city_code": city, "variant_code": variant})
                else:
                    meal = build_one(city, variant, target)
                write_json(out_path, meal)
                succeeded += 1
            except pipeline.MenuUnavailable as exc:
                msg = str(exc)
                print(f"INFO {city}/{variant}: {msg}", flush=True)
                write_json(out_path, {
                    "ok": True,
                    "available": False,
                    "city": pipeline.CITY_LABEL.get(city, city),
                    "city_code": city,
                    "variant_code": variant,
                    "date": target.isoformat(),
                    "dishes": [],
                    "meal_nutrition": {},
                    "monthly_nutrition": {},
                    "message": msg,
                    "source_page": pipeline.SOURCES.get(city),
                    "built_at": datetime.now(ZoneInfo("Asia/Tokyo")).isoformat(timespec="seconds"),
                })
                succeeded += 1
            except Exception as exc:
                msg = str(exc)
                print(f"ERROR {city}/{variant}: {msg}", flush=True)
                write_json(out_path, {
                    "ok": False,
                    "city": pipeline.CITY_LABEL.get(city, city),
                    "city_code": city,
                    "variant_code": variant,
                    "date": target.isoformat(),
                    "error": msg,
                    "source_page": pipeline.SOURCES.get(city),
                    "built_at": datetime.now(ZoneInfo("Asia/Tokyo")).isoformat(timespec="seconds"),
                })
                errors.append({"city": city, "variant": variant, "error": msg})

    manifest_path = ROOT / "site" / "data" / "manifest.json"
    try:
        manifest = json.loads(manifest_path.read_text(encoding="utf-8")) if manifest_path.exists() else {}
    except Exception:
        manifest = {}
    dates = set(manifest.get("dates", []))
    dates.add(target.isoformat())
    manifest.update({
        "dates": sorted(dates, reverse=True)[:90],
        "latest": target.isoformat(),
        "last_build": datetime.now(ZoneInfo("Asia/Tokyo")).isoformat(timespec="seconds"),
        "errors": errors,
    })
    write_json(manifest_path, manifest)

    print(f"DONE: {succeeded} variants built, {len(errors)} errors")
    # Don't fail the entire site if one municipality layout changes; successful cities still publish.
    if succeeded == 0:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
