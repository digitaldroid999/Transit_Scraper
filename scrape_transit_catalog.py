#!/usr/bin/env python3
"""
Scrape Transit Inc. catalog API into a flat Excel export (one or more workbooks if row limit exceeded).
"""
from __future__ import annotations

import argparse
import csv
import json
import logging
import os
import time
from pathlib import Path
from typing import Any, Callable, Optional

import requests
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Module config
# ---------------------------------------------------------------------------

BASE_URL = "https://servicesapi.transitinc.com/api/V1/"
DEFAULT_SHIPTO_PRODUCTS = ""
DEFAULT_SHIPTO_LOOKUP = "ST-LA 01"

RETRY_ATTEMPTS = 5
RETRY_BACKOFF_BASE = 1.5
REQUEST_DELAY_MIN = 0.5
REQUEST_DELAY_MAX = 0.8

# Excel row limit (row 1 = header)
MAX_DATA_ROWS_PER_FILE = 1_048_575

EXCEL_COLUMNS = [
    "year",
    "make",
    "model",
    "category",
    "part type",
    "position",
    "fitment precision",
    "part#",
    "part# 2",
    "brand",
    "price",
    "image",
]

# Same column order for CSV exports (e.g. output/result.csv)
OUTPUT_COLUMNS = EXCEL_COLUMNS

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

LOG_FORMAT = "%(asctime)s %(levelname)s %(message)s"
DATE_FMT = "%Y-%m-%d %H:%M:%S"


def setup_logging() -> None:
    logging.basicConfig(level=logging.INFO, format=LOG_FORMAT, datefmt=DATE_FMT)


def log(msg: str, *args: Any) -> None:
    logging.info(msg, *args)


def ensure_dir(p: Path) -> None:
    p.mkdir(parents=True, exist_ok=True)


def read_scraped_years(csv_path: Path) -> set[str]:
    """Distinct values in the `year` column of an existing result CSV (UTF-8 with optional BOM)."""
    if not csv_path.exists() or csv_path.stat().st_size == 0:
        return set()
    years: set[str] = set()
    try:
        with open(csv_path, newline="", encoding="utf-8-sig") as f:
            reader = csv.reader(f)
            header = next(reader, None)
            if not header:
                return set()
            try:
                yi = header.index("year")
            except ValueError:
                return set()
            for row in reader:
                if len(row) > yi:
                    y = row[yi].strip()
                    if y:
                        years.add(y)
    except OSError:
        return set()
    return years


def count_rows_by_year(csv_path: Path) -> dict[str, int]:
    """Row counts per `year` in result.csv (for UI)."""
    counts: dict[str, int] = {}
    if not csv_path.exists() or csv_path.stat().st_size == 0:
        return counts
    try:
        with open(csv_path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            if not reader.fieldnames or "year" not in reader.fieldnames:
                return counts
            for row in reader:
                y = (row.get("year") or "").strip()
                if y:
                    counts[y] = counts.get(y, 0) + 1
    except OSError:
        return counts
    return counts


def make_resume_key(year: str, make: str, model: str, category: str, part_num: str) -> tuple[str, str, str, str, str]:
    """Stable key matching result.csv columns (strip only)."""
    return (
        str(year).strip(),
        str(make).strip(),
        str(model).strip(),
        str(category).strip(),
        str(part_num).strip(),
    )


def read_scraped_product_keys(csv_path: Path, year_filter: Optional[str] = None) -> set[tuple[str, str, str, str, str]]:
    """
    Keys (year, make, model, category, part#) already present in result.csv.
    If ``year_filter`` is set, only rows for that catalog year are loaded (smaller set for resume).
    """
    keys: set[tuple[str, str, str, str, str]] = set()
    if not csv_path.exists() or csv_path.stat().st_size == 0:
        return keys
    yf = year_filter.strip() if year_filter else None
    try:
        with open(csv_path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            if not reader.fieldnames:
                return keys
            need = ("year", "make", "model", "category", "part#")
            if not all(h in reader.fieldnames for h in need):
                return keys
            for row in reader:
                y = (row.get("year") or "").strip()
                if yf and y != yf:
                    continue
                mk = (row.get("make") or "").strip()
                mo = (row.get("model") or "").strip()
                cat = (row.get("category") or "").strip()
                pn = (row.get("part#") or "").strip()
                keys.add(make_resume_key(y, mk, mo, cat, pn))
    except OSError:
        return keys
    return keys


def _env_clean(*keys: str) -> str:
    for k in keys:
        v = os.environ.get(k)
        if v is None or not str(v).strip():
            continue
        return str(v).strip().strip('"').strip("'")
    return ""


def _strval(x: Any) -> str:
    if x is None:
        return ""
    return str(x).strip()


def first_image_url(lookup_payload: Any) -> str:
    if not isinstance(lookup_payload, dict):
        return ""
    prod = lookup_payload.get("Product") or {}
    urls = prod.get("ImageUrls") or prod.get("imageUrls") or []
    if isinstance(urls, list) and urls:
        u = urls[0]
        return str(u).strip() if u else ""
    return ""


def row_from_product(
    year: str,
    make: str,
    model: str,
    category: str,
    p: dict[str, Any],
    lookup: Any,
) -> dict[str, Any]:
    lookup_d = lookup if isinstance(lookup, dict) else {}
    part_num = _strval(p.get("Lookup"))
    pn2_candidate = _strval(p.get("ICSPprod"))
    aimco = _strval(p.get("AimcoNumber"))
    if pn2_candidate and pn2_candidate.replace("-", "").upper() != part_num.replace("-", "").upper():
        part2 = pn2_candidate
    else:
        part2 = aimco or _strval(p.get("ICSECprod"))

    price = p.get("Price")
    if price is None and isinstance(lookup_d.get("Live"), dict):
        price = lookup_d["Live"].get("Price")

    img = first_image_url(lookup_d)

    return {
        "year": year,
        "make": make,
        "model": model,
        "category": category,
        "part type": _strval(p.get("PartType")),
        "position": _strval(p.get("Position")),
        "fitment precision": _strval(p.get("FitmentPrecision")),
        "part#": part_num,
        "part# 2": part2,
        "brand": _strval(p.get("MfrLabel")),
        "price": price if price is not None else "",
        "image": img,
    }


class CatalogCsvWriter:
    """Append-only CSV; writes header only for a new/empty file; flushes after each row."""

    def __init__(self, path: Path) -> None:
        self.path = path.resolve()
        ensure_dir(self.path.parent)
        new_file = not self.path.exists() or self.path.stat().st_size == 0
        self._f = open(self.path, "a", newline="", encoding="utf-8-sig")
        self._writer = csv.DictWriter(
            self._f,
            fieldnames=OUTPUT_COLUMNS,
            extrasaction="ignore",
            quoting=csv.QUOTE_MINIMAL,
        )
        if new_file:
            self._writer.writeheader()
            self._f.flush()

    def add(self, row: dict[str, Any]) -> None:
        self._writer.writerow({k: row.get(k, "") for k in OUTPUT_COLUMNS})
        self._f.flush()

    def close(self) -> None:
        try:
            self._f.close()
        except OSError:
            pass


class CatalogXlsxWriter:
    """Appends one catalog row at a time and saves the workbook after each product (crash-safe progress)."""

    def __init__(self, out_dir: Path, basename: str = "transit_catalog") -> None:
        self.out_dir = out_dir.resolve()
        ensure_dir(self.out_dir)
        self.basename = basename
        self._link_font = Font(color="0563C1", underline="single")
        self._wb: Optional[Workbook] = None
        self._ws: Any = None
        self._current_path: Optional[Path] = None
        self._used_numbered = False
        self._part_index = 0
        self._data_rows_in_file = 0
        self._total_written = 0
        self._image_col = EXCEL_COLUMNS.index("image") + 1
        self._part_col = EXCEL_COLUMNS.index("part#") + 1

    def add(self, row: dict[str, Any]) -> None:
        if self._wb is None:
            self._start_first_file()
        if self._data_rows_in_file >= MAX_DATA_ROWS_PER_FILE:
            self._roll_to_next_file()
        self._append_row(row)
        self._data_rows_in_file += 1
        self._total_written += 1
        assert self._wb is not None and self._current_path is not None
        self._wb.save(self._current_path)

    def close(self) -> None:
        log("Wrote %d total data rows under %s", self._total_written, self.out_dir)

    def _init_sheet(self, ws: Any) -> None:
        ws.title = "catalog"
        for col, h in enumerate(EXCEL_COLUMNS, 1):
            ws.cell(row=1, column=col, value=h)
        for col in range(1, len(EXCEL_COLUMNS) + 1):
            ws.column_dimensions[get_column_letter(col)].width = min(56, max(10, len(EXCEL_COLUMNS[col - 1]) + 2))

    def _start_first_file(self) -> None:
        self._current_path = self.out_dir / f"{self.basename}.xlsx"
        self._wb = Workbook()
        self._ws = self._wb.active
        self._init_sheet(self._ws)
        self._data_rows_in_file = 0

    def _roll_to_next_file(self) -> None:
        assert self._current_path is not None
        single_name = self.out_dir / f"{self.basename}.xlsx"
        if not self._used_numbered and self._current_path == single_name and single_name.exists():
            numbered_first = self.out_dir / f"{self.basename}_001.xlsx"
            single_name.rename(numbered_first)
            self._current_path = numbered_first
            self._used_numbered = True
            self._part_index = 2
        else:
            if not self._used_numbered:
                self._used_numbered = True
                self._part_index = 2
            else:
                self._part_index += 1
        self._current_path = self.out_dir / f"{self.basename}_{self._part_index:03d}.xlsx"
        self._wb = Workbook()
        self._ws = self._wb.active
        self._init_sheet(self._ws)
        self._data_rows_in_file = 0

    def _append_row(self, row: dict[str, Any]) -> None:
        assert self._ws is not None
        r = self._ws.max_row + 1
        for col, h in enumerate(EXCEL_COLUMNS, 1):
            val = row.get(h, "")
            cell = self._ws.cell(row=r, column=col, value=val)
            if col == self._image_col and val:
                cell.hyperlink = str(val)
                cell.font = self._link_font
            if col == self._part_col and val:
                img_url = row.get("image") or ""
                if img_url:
                    cell.hyperlink = str(img_url)
                    cell.font = self._link_font


# ---------------------------------------------------------------------------
# TransitScraper
# ---------------------------------------------------------------------------


class TransitScraper:
    """Catalog crawler; session context (ARSCrp, ARSSrp, whse) from env or class defaults."""

    ARSCrp = "a7508a5a-6b48-0980-3214-9d6f8002c6b4"
    ARSSrp = "cece23d2-e120-e4ae-6d14-7991d0a6355e"
    whse = "010"
    otherWhses = "001,014"

    def __init__(
        self,
        session: requests.Session,
        *,
        out_root: Path,
        year_filter: Optional[str] = None,
        output_basename: str = "transit_catalog",
        progress_cb: Optional[Callable[[str], None]] = None,
    ) -> None:
        self.session = session
        self.out_root = out_root.resolve()
        self.year_filter = year_filter
        self.output_basename = output_basename
        self.progress_cb = progress_cb
        self.arscrp: str = ""
        self.arssrp: str = ""
        self.whse_code: str = ""
        self.other_whses: str = ""

    def _notify(self, msg: str, *args: Any) -> None:
        log(msg, *args)
        if self.progress_cb:
            try:
                self.progress_cb(msg % args if args else msg)
            except (TypeError, ValueError):
                self.progress_cb(str(msg))

    def load_session_context(self) -> None:
        cls = type(self)
        self.arscrp = _env_clean("ARSCrp", "TRANSIT_ARSCRP") or cls.ARSCrp
        self.arssrp = _env_clean("ARSSrp", "TRANSIT_ARSSRP") or cls.ARSSrp
        self.whse_code = _env_clean("whse", "TRANSIT_WHSE", "WHSE") or cls.whse
        self.other_whses = _env_clean("otherWhses", "TRANSIT_OTHER_WHSES") or cls.otherWhses
        self._notify(
            "Session context: whse=%s ARSCrp=%s… ARSSrp=%s…",
            self.whse_code,
            self.arscrp[:8],
            self.arssrp[:8],
        )

    def jitter_delay(self) -> None:
        import random

        time.sleep(random.uniform(REQUEST_DELAY_MIN, REQUEST_DELAY_MAX))

    def request_json(
        self,
        method: str,
        path: str,
        *,
        params: Optional[dict[str, Any]] = None,
        label: str = "",
    ) -> tuple[int, Any]:
        url = BASE_URL.rstrip("/") + "/" + path.lstrip("/")
        last_exc: Optional[Exception] = None
        for attempt in range(1, RETRY_ATTEMPTS + 1):
            try:
                self.jitter_delay()
                r = self.session.request(method, url, params=params or {}, timeout=60)
                text = r.text
                if r.status_code >= 500 or r.status_code == 429:
                    wait = RETRY_BACKOFF_BASE**attempt
                    log(
                        "HTTP %s on %s (%s), retry %s/%s in %.1fs",
                        r.status_code,
                        label or path,
                        url,
                        attempt,
                        RETRY_ATTEMPTS,
                        wait,
                    )
                    if attempt >= RETRY_ATTEMPTS:
                        try:
                            data = json.loads(text) if text else None
                        except json.JSONDecodeError:
                            data = {"_raw": text}
                        return r.status_code, data
                    time.sleep(wait)
                    continue
                try:
                    data = json.loads(text) if text else None
                except json.JSONDecodeError:
                    log("Non-JSON response %s for %s: %s...", r.status_code, label, text[:200])
                    return r.status_code, {"_raw": text}
                return r.status_code, data
            except requests.RequestException as e:
                last_exc = e
                wait = RETRY_BACKOFF_BASE**attempt
                log("Request error %s (%s), retry %s/%s in %.1fs: %s", label or path, url, attempt, RETRY_ATTEMPTS, wait, e)
                time.sleep(wait)
        if last_exc:
            raise RuntimeError(f"Failed after {RETRY_ATTEMPTS} attempts: {label or path}") from last_exc
        raise RuntimeError(f"No response after {RETRY_ATTEMPTS} attempts: {label or path}")

    def run_crawl(self, writer: Optional[Any] = None) -> None:
        if writer is None:
            writer = CatalogXlsxWriter(self.out_root, basename=self.output_basename)
        resume_keys: set[tuple[str, str, str, str, str]] = set()
        if isinstance(writer, CatalogCsvWriter):
            resume_keys = read_scraped_product_keys(writer.path, self.year_filter)
            self._notify(
                "Resume from result.csv: %d product row(s) already stored (duplicates will be skipped)",
                len(resume_keys),
            )
        try:
            status, years_payload = self.request_json("GET", "Catalog/GetYears", label="GetYears")
            if status >= 400:
                raise RuntimeError(f"GetYears failed: HTTP {status}")

            years_raw = as_list(years_payload)
            years = [normalize_year_slug(y) for y in years_raw]
            if self.year_filter:
                years = [y for y in years if y == self.year_filter]
                if not years:
                    self._notify(
                        "No year matching filter %r (available: %s)",
                        self.year_filter,
                        [normalize_year_slug(y) for y in years_raw][:20],
                    )
                    return

            self._notify("Years to crawl: %s (%d)", years, len(years))

            for year in years:
                self._notify("Starting year %s", year)
                status, makes_payload = self.request_json(
                    "GET",
                    "Catalog/GetMakes",
                    params={"yearSlug": year},
                    label=f"GetMakes year={year}",
                )
                if status >= 400:
                    self._notify("Skip year %s: GetMakes HTTP %s", year, status)
                    continue
                makes = as_list(makes_payload)
                self._notify("Year %s: %d makes", year, len(makes))

                for make_item in makes:
                    make = pick_slug(make_item)
                    status, models_payload = self.request_json(
                        "GET",
                        "Catalog/GetModels",
                        params={"yearSlug": year, "makeSlug": make},
                        label=f"GetModels year={year} make={make}",
                    )
                    if status >= 400:
                        self._notify("Skip make %s/%s: GetModels HTTP %s", year, make, status)
                        continue
                    models = as_list(models_payload)
                    self._notify("  Make %s: %d models", make, len(models))

                    for model_item in models:
                        model = pick_slug(model_item)
                        status, categories_payload = self.request_json(
                            "GET",
                            "Catalog/GetCategories",
                            params={
                                "yearSlug": year,
                                "makeSlug": make,
                                "modelSlug": model,
                                "whse": self.whse_code,
                            },
                            label=f"GetCategories {year}/{make}/{model}",
                        )
                        if status >= 400:
                            self._notify("Skip model %s/%s/%s: GetCategories HTTP %s", year, make, model, status)
                            continue
                        categories = as_list(categories_payload)
                        self._notify("    Model %s: %d categories", model, len(categories))

                        for cat_item in categories:
                            category = pick_slug(cat_item)

                            status, products_payload = self.request_json(
                                "GET",
                                "Catalog/GetProducts",
                                params={
                                    "yearSlug": year,
                                    "makeSlug": make,
                                    "modelSlug": model,
                                    "categorySlug": category,
                                    "whse": self.whse_code,
                                    "ARSCrp": self.arscrp,
                                    "ARSSrp": self.arssrp,
                                    "shipto": DEFAULT_SHIPTO_PRODUCTS,
                                },
                                label=f"GetProducts {year}/{make}/{model}/{category}",
                            )
                            if status >= 400:
                                self._notify("Skip category %s: GetProducts HTTP %s", category, status)
                                continue

                            arscrp_for_lookup = extract_arscrp(products_payload) or self.arscrp
                            products_list = product_dicts_from_payload(products_payload)
                            self._notify("      Category %s: %d products", category, len(products_list))

                            skipped_here = 0
                            for p in products_list:
                                part_num = _strval(p.get("Lookup"))
                                key = make_resume_key(year, make, model, category, part_num)
                                if key in resume_keys:
                                    skipped_here += 1
                                    continue
                                pid = product_lookup_id_from_dict(p)
                                lookup: Any = {}
                                if pid and arscrp_for_lookup:
                                    st, info = self.request_json(
                                        "GET",
                                        "Product/GetProductLookupInfo",
                                        params={
                                            "productLookupId": pid,
                                            "whse": self.whse_code,
                                            "ARSCrp": arscrp_for_lookup,
                                            "shipto": DEFAULT_SHIPTO_LOOKUP,
                                            "otherWhses": self.other_whses,
                                        },
                                        label=f"GetProductLookupInfo id={pid}",
                                    )
                                    if st < 400:
                                        lookup = info
                                row = row_from_product(year, make, model, category, p, lookup)
                                writer.add(row)
                                resume_keys.add(key)
                                self._notify(
                                    "Saved: %s | %s | %s | %s | %s",
                                    year,
                                    make,
                                    model,
                                    category,
                                    row.get("part#", ""),
                                )
                            if skipped_here:
                                self._notify(
                                    "      Category %s: skipped %d already in result.csv",
                                    category,
                                    skipped_here,
                                )
        finally:
            writer.close()


def fetch_catalog_years(session: requests.Session) -> list[str]:
    """Year slugs from ``Catalog/GetYears`` (uses session context from env / defaults)."""
    probe = TransitScraper(session, out_root=Path("."))
    probe.load_session_context()
    status, years_payload = probe.request_json("GET", "Catalog/GetYears", label="GetYears")
    if status >= 400:
        raise RuntimeError(f"GetYears failed: HTTP {status}")
    return [normalize_year_slug(y) for y in as_list(years_payload)]


def build_session(auth_cookie: str, build_number: str) -> requests.Session:
    s = requests.Session()
    s.headers.update(
        {
            "Accept": "application/json",
            "User-Agent": "TransitCatalogScraper/1.0",
            "x-buildnumber": build_number or "",
        }
    )
    if auth_cookie:
        s.cookies.set("B2B.API.Auth", auth_cookie, domain="servicesapi.transitinc.com", path="/")
    return s


def as_list(x: Any) -> list[Any]:
    if x is None:
        return []
    if isinstance(x, list):
        return x
    if isinstance(x, dict):
        for key in (
            "Results",
            "items",
            "data",
            "result",
            "results",
            "value",
            "years",
            "makes",
            "models",
            "categories",
            "products",
        ):
            if key in x and isinstance(x[key], list):
                return x[key]
        return [x]
    return [x]


def product_dicts_from_payload(payload: Any) -> list[dict[str, Any]]:
    """Product rows from GetProducts (expects Results or similar)."""
    raw = as_list(payload)
    out: list[dict[str, Any]] = []
    for item in raw:
        if isinstance(item, dict):
            out.append(item)
    return out


def pick_slug(item: Any, fallback_keys: tuple[str, ...] = ("slug", "Slug", "id", "Id", "name", "Name")) -> str:
    if isinstance(item, str):
        return item
    if not isinstance(item, dict):
        return str(item)
    for k in fallback_keys:
        if k in item and item[k] is not None:
            return str(item[k])
    return json.dumps(item, sort_keys=True)[:80]


def extract_arscrp(payload: Any) -> Optional[str]:
    if payload is None:
        return None
    if isinstance(payload, str):
        return None
    if isinstance(payload, dict):
        for key in ("ARSCrp", "arscrp", "ARSCRP", "arsCrp"):
            if key in payload and payload[key]:
                return str(payload[key])
        for v in payload.values():
            found = extract_arscrp(v)
            if found:
                return found
    if isinstance(payload, list):
        for el in payload[:50]:
            found = extract_arscrp(el)
            if found:
                return found
    return None


def product_lookup_id_from_dict(p: dict[str, Any]) -> str:
    for key in ("ProductLookupId", "productLookupId", "productLookupID"):
        v = p.get(key)
        if v is not None:
            s = str(v).strip()
            if s:
                return s
    return ""


def normalize_year_slug(year_item: Any) -> str:
    if isinstance(year_item, dict):
        for k in ("yearSlug", "slug", "year", "Year", "value", "Value"):
            if k in year_item and year_item[k] is not None:
                return str(year_item[k])
    return pick_slug(year_item)


def load_auth_cookie(args: argparse.Namespace) -> str:
    if getattr(args, "cookie", None):
        return str(args.cookie).strip()
    env_file = getattr(args, "config", None)
    if env_file and Path(env_file).is_file():
        load_dotenv(env_file)
    else:
        load_dotenv(Path(".env"))
    return (os.environ.get("B2B_API_AUTH") or os.environ.get("B2B_API_AUTH_COOKIE") or "").strip()


def main(argv: Optional[list[str]] = None) -> int:
    setup_logging()
    p = argparse.ArgumentParser(
        description="Scrape Transit Inc. catalog into transit_catalog.xlsx (or split files if row limit exceeded)."
    )
    p.add_argument("--cookie", help="B2B.API.Auth cookie value (overrides env)")
    p.add_argument("--config", type=Path, help="Path to .env or config file with B2B_API_AUTH")
    p.add_argument("--year", dest="year_filter", help="Only crawl this year slug (e.g. 2026)")
    p.add_argument("--out", type=Path, default=Path("."), help="Output directory for Excel file(s)")
    p.add_argument(
        "--basename",
        default="transit_catalog",
        help="Base filename without extension (default: transit_catalog)",
    )
    p.add_argument(
        "--build-number",
        dest="build_number",
        help="x-buildnumber header (or set TRANSIT_X_BUILDNUMBER)",
    )
    args = p.parse_args(argv)

    auth = load_auth_cookie(args)
    if not auth:
        log("Missing auth: set B2B_API_AUTH in .env (or --config path), or pass --cookie")
        return 1

    build_number = (
        args.build_number
        or os.environ.get("TRANSIT_X_BUILDNUMBER")
        or os.environ.get("X_BUILDNUMBER")
        or ""
    )

    session = build_session(auth, build_number)
    scraper = TransitScraper(
        session,
        out_root=args.out.resolve(),
        year_filter=args.year_filter,
        output_basename=args.basename,
    )
    scraper.load_session_context()

    try:
        scraper.run_crawl()
    except KeyboardInterrupt:
        log("Interrupted")
        return 130
    except Exception as e:
        log("Fatal: %s", e, exc_info=True)
        return 1
    log("Done.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
