import argparse
import json
import math
import os
import random
import re
import sys
import time
import traceback
from typing import Any, Dict, Optional
from datetime import datetime
from urllib.error import HTTPError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# ---- Configurable defaults ----
DEFAULT_MIN_RATING = 4.0
DEFAULT_MIN_REVIEWS = 10
DEFAULT_BIAS_RADIUS = 5000
DEFAULT_MAX_QUERIES = 25
DEFAULT_MAX_RESULTS = 50
DEFAULT_TIMEOUT = 20
DEFAULT_RETRIES = 2

CONFIG_FILENAME = "lead_finder.config.json"
OUTPUT_STATUS_FILE = "last_run_output.txt"
HARDCODED_API_KEY = ""

# Broad queries to maximize coverage without niche input
QUERY_TEMPLATES = [
    "business in {neighborhood} Calgary",
    "service in {neighborhood} Calgary",
    "store in {neighborhood} Calgary",
    "contractor in {neighborhood} Calgary",
    "shop in {neighborhood} Calgary",
]

# Broader category sweep to improve coverage
CATEGORY_SEEDS = [
    "restaurant",
    "cafe",
    "bakery",
    "pizza",
    "fast food",
    "coffee shop",
    "barber",
    "hair salon",
    "nail salon",
    "spa",
    "massage",
    "yoga",
    "martial arts",
    "gym",
    "dentist",
    "denturist",
    "chiropractor",
    "physiotherapist",
    "clinic",
    "walk-in clinic",
    "optometrist",
    "optical",
    "vet",
    "plumber",
    "electrician",
    "hvac",
    "auto repair",
    "tire shop",
    "car wash",
    "gas station",
    "daycare",
    "tutoring",
    "music school",
    "pet grooming",
    "pet store",
    "grocery",
    "convenience store",
    "pharmacy",
    "liquor store",
    "laundromat",
    "dry cleaner",
    "florist",
    "hardware store",
    "insurance",
    "real estate",
    "accountant",
    "lawyer",
    "printing",
    "sign shop",
    "tailor",
    "shoe repair",
    "tattoo",
    "photography",
    "party rentals",
    "event venue",
    "catering",
    "takeout",
    "delivery",
    "roofing",
    "landscaping",
    "cleaning service",
    "movers",
    "storage",
]

# Cost estimates (rough, for safety warning only)
TEXT_SEARCH_COST = 0.032  # approx cost per text search
DETAILS_COST = 0.017  # approx cost per place details

EXCLUDED_TYPES = {
    "point_of_interest",
    "establishment",
    "store",
    "business",
    "place_of_worship",
    "political",
    "locality",
    "sublocality",
    "neighborhood",
    "route",
    "premise",
    "street_address",
}

COLUMNS = [
    "Date",
    "Business Name",
    "Primary Category",
    "Phone (Raw)",
    "Google Maps Link",
    "Rating",
    "Review Count",
    "Lead Score",
    "Inclusion Reason",
    "Street Address",
]


def _print_info(message: str, verbosity: str) -> None:
    if verbosity != "quiet":
        print(message)


def _print_verbose(message: str, verbosity: str) -> None:
    if verbosity == "verbose":
        print(message)


def _print_error(message: str) -> None:
    print(message)


def _print_welcome() -> None:
    print("Lead Finder - Google Places (no-website leads)")
    print()
    print("Modes:")
    print("- Default: interactive prompts with normal progress output.")
    print("- --quiet: minimal output (errors + final file path).")
    print("- --verbose: extra detail (API status, retries, geo bounds).")
    print("- --dry-run: show planned queries and cost estimate, no API calls.")
    print()
    print("Advanced options:")
    print("- --min-rating N  Minimum rating filter (default 4.0)")
    print("- --min-reviews N Minimum review count filter (default 10)")
    print("- --bias-radius N Search bias radius in meters (default 5000)")
    print("- --max-queries N Cap on text queries (default 25)")
    print()
    print("API key:")
    print("- Primary: config/lead_finder.config.json (google_api_key)")
    print("- Fallback: environment variable GOOGLE_MAPS_API_KEY")
    print()
    print("Examples:")
    print("- python src\\lead_finder.py --help")
    print("- python src\\lead_finder.py --dry-run --verbose")
    print()


def _sanitize_filename(text: str) -> str:
    cleaned = re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_")
    return cleaned or "area"


def _sanitize_display_filename(text: str) -> str:
    cleaned = re.sub(r"[\\/:*?\"<>|]", " ", text)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned or "Neighborhood"


def _project_root() -> str:
    return os.path.abspath(os.path.join(os.path.dirname(__file__), os.pardir))


def _primary_category(types):
    if not types:
        return "Other"
    for t in types:
        if t not in EXCLUDED_TYPES:
            return t.replace("_", " ").title()
    return "Other"


def _sleep_jitter():
    time.sleep(random.uniform(0.15, 0.35))


def _sleep_backoff(attempt: int) -> None:
    time.sleep((0.5 * (2**attempt)) + random.uniform(0.1, 0.3))


def _lead_score(rating, review_count):
    return round(rating * math.log(review_count + 1), 2)


def _inclusion_reason(rating, review_count):
    return f"No website; rating {rating}; {review_count} reviews"


def _estimate_cost(text_search_calls, details_calls):
    return text_search_calls * TEXT_SEARCH_COST + details_calls * DETAILS_COST


def _should_retry(error_payload: Dict[str, Any], http_status: Optional[int]) -> bool:
    if http_status in {429, 500, 502, 503, 504}:
        return True
    status = (error_payload.get("error") or {}).get("status")
    return status in {"RESOURCE_EXHAUSTED", "UNAVAILABLE", "INTERNAL", "UNKNOWN"}


def _api_request_json(
    method: str,
    url: str,
    payload: Optional[Dict[str, Any]] = None,
    headers: Optional[Dict[str, str]] = None,
    timeout: int = DEFAULT_TIMEOUT,
    retries: int = DEFAULT_RETRIES,
    verbosity: str = "normal",
):
    body = json.dumps(payload).encode("utf-8") if payload is not None else None
    request_headers = {"Content-Type": "application/json"} if payload is not None else {}
    if headers:
        request_headers.update(headers)

    last_error = {"error": {"status": "UNKNOWN", "message": "Unknown error"}}
    for attempt in range(retries + 1):
        try:
            request = Request(url, data=body, headers=request_headers, method=method)
            with urlopen(request, timeout=timeout) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except HTTPError as exc:
            try:
                error_payload = json.loads(exc.read().decode("utf-8"))
            except Exception:
                error_payload = {"error": {"status": "HTTP_ERROR", "message": str(exc)}}
            last_error = error_payload
            if _should_retry(error_payload, exc.code) and attempt < retries:
                _print_verbose(
                    f"Request failed ({exc.code}); retrying ({attempt + 1}/{retries})...",
                    verbosity,
                )
                _sleep_backoff(attempt)
                continue
            return error_payload
        except Exception as exc:
            last_error = {"error": {"status": "REQUEST_ERROR", "message": str(exc)}}
            if attempt < retries:
                _print_verbose(
                    f"Request error; retrying ({attempt + 1}/{retries})...",
                    verbosity,
                )
                _sleep_backoff(attempt)
                continue
            return last_error
    return last_error


def _api_get(url, headers=None, verbosity: str = "normal"):
    return _api_request_json("GET", url, headers=headers, verbosity=verbosity)


def _api_get_params(url, params, verbosity: str = "normal"):
    qs = urlencode(params)
    full_url = f"{url}?{qs}"
    return _api_get(full_url, verbosity=verbosity)


def _api_post_json(url, payload, headers=None, verbosity: str = "normal"):
    return _api_request_json("POST", url, payload=payload, headers=headers, verbosity=verbosity)


def _load_config_key(config_path: str) -> Optional[str]:
    if not os.path.exists(config_path):
        return None
    with open(config_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    key = str(data.get("google_api_key", "")).strip()
    return key or None


def _resolve_api_key(config_path: str, verbosity: str) -> Optional[str]:
    if HARDCODED_API_KEY:
        return HARDCODED_API_KEY

    try:
        config_key = _load_config_key(config_path)
    except json.JSONDecodeError:
        _print_error(
            f"Config file is not valid JSON: {config_path}\n"
            "Fix the file or delete it so the env var can be used."
        )
        return None
    except OSError as exc:
        _print_error(f"Unable to read config file: {config_path} ({exc})")
        return None

    if config_key:
        return config_key

    env_key = os.getenv("GOOGLE_MAPS_API_KEY")
    if env_key:
        return env_key

    _print_error(
        "Missing API key. Set one of the following:\n"
        f"- {config_path} with a google_api_key value\n"
        "- Environment variable: GOOGLE_MAPS_API_KEY"
    )
    return None


def _write_status_file(
    status_path: str,
    csv_path: Optional[str],
    csv_ok: bool,
    xlsx_path: Optional[str],
    xlsx_ok: bool,
    message: Optional[str] = None,
):
    lines = []
    if message:
        lines.append(f"Status: {message}")
    if csv_path:
        lines.append(f"CSV: {csv_path} ({'ok' if csv_ok else 'failed'})")
    if xlsx_path:
        lines.append(f"XLSX: {xlsx_path} ({'ok' if xlsx_ok else 'failed'})")
    if not lines:
        lines.append("Status: no output")
    with open(status_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def _parse_args():
    description = "Lead Finder - Google Places (no-website leads)"
    epilog = (
        "Modes:\n"
        "  default  Normal progress output\n"
        "  --verbose  Extra detail (API status, retries, geo bounds)\n"
        "  --quiet    Minimal output (errors + final output files only)\n"
        "\nExamples:\n"
        "  python lead_finder.py --area \"Panorama Hills\" --max-results 50\n"
        "  python lead_finder.py --dry-run --verbose"
    )

    parser = argparse.ArgumentParser(
        description=description,
        epilog=epilog,
        formatter_class=argparse.RawTextHelpFormatter,
    )
    parser.add_argument("--area", help="Neighborhood/area (prompted if missing)")
    parser.add_argument(
        "--max-results",
        type=int,
        help=f"Max results (default {DEFAULT_MAX_RESULTS}, hard cap 100)",
    )
    parser.add_argument("--dry-run", action="store_true", help="Show plan/cost only")
    parser.add_argument(
        "--min-rating",
        type=float,
        default=DEFAULT_MIN_RATING,
        help=f"Minimum rating (default {DEFAULT_MIN_RATING})",
    )
    parser.add_argument(
        "--min-reviews",
        type=int,
        default=DEFAULT_MIN_REVIEWS,
        help=f"Minimum reviews (default {DEFAULT_MIN_REVIEWS})",
    )
    parser.add_argument(
        "--bias-radius",
        type=int,
        default=DEFAULT_BIAS_RADIUS,
        help=f"Bias radius in meters (default {DEFAULT_BIAS_RADIUS})",
    )
    parser.add_argument(
        "--max-queries",
        type=int,
        default=DEFAULT_MAX_QUERIES,
        help=f"Cap on text queries (default {DEFAULT_MAX_QUERIES})",
    )
    verbosity_group = parser.add_mutually_exclusive_group()
    verbosity_group.add_argument("--verbose", action="store_true", help="More detail")
    verbosity_group.add_argument("--quiet", action="store_true", help="Minimal output")
    return parser.parse_args()


def main() -> int:
    args = _parse_args()
    verbosity = "quiet" if args.quiet else "verbose" if args.verbose else "normal"

    _print_welcome()
    if os.getenv("LEAD_FINDER_INTRO_ONLY") == "1":
        return 0

    neighborhood = args.area
    if not neighborhood:
        neighborhood = input("Neighborhood/area: ").strip()
    if not neighborhood:
        _print_error("Neighborhood is required.")
        return 1

    max_results = args.max_results
    if max_results is None:
        max_results_raw = input(
            f"Max results (default {DEFAULT_MAX_RESULTS}, hard cap 100): "
        ).strip()
        if max_results_raw:
            try:
                max_results = int(max_results_raw)
            except ValueError:
                _print_info("Invalid number; using default 50.", verbosity)
                max_results = DEFAULT_MAX_RESULTS
        else:
            max_results = DEFAULT_MAX_RESULTS

    if max_results > 100:
        _print_info("Max results capped at 100.", verbosity)
        max_results = 100
    if max_results < 1:
        _print_info("Max results minimum is 1.", verbosity)
        max_results = 1

    project_root = _project_root()
    config_path = os.path.join(project_root, "config", CONFIG_FILENAME)
    api_key = _resolve_api_key(config_path, verbosity)
    if not api_key and not args.dry_run:
        status_path = os.path.join(project_root, OUTPUT_STATUS_FILE)
        _write_status_file(status_path, None, False, None, False, "missing API key")
        return 1

    geo = None
    geo_rectangle = None
    if not args.dry_run and api_key:
        geocode_url = "https://maps.googleapis.com/maps/api/geocode/json"
        geocode_params = {
            "address": f"{neighborhood} Calgary",
            "key": api_key,
        }
        geocode_data = _api_get_params(geocode_url, geocode_params, verbosity=verbosity)
        if verbosity == "verbose":
            status = geocode_data.get("status")
            if status:
                _print_verbose(f"Geocode status: {status}", verbosity)
        geocode_results = geocode_data.get("results", [])
        if isinstance(geocode_results, list) and geocode_results:
            first_result = geocode_results[0] if isinstance(geocode_results[0], dict) else {}
            geometry = first_result.get("geometry", {})
            location = geometry.get("location", {})
            if "lat" in location and "lng" in location:
                geo = {"latitude": location["lat"], "longitude": location["lng"]}
                _print_verbose(
                    f"Geocode center: {geo['latitude']:.6f}, {geo['longitude']:.6f}",
                    verbosity,
                )
            viewport = geometry.get("viewport", {})
            sw = viewport.get("southwest", {})
            ne = viewport.get("northeast", {})
            if "lat" in sw and "lng" in sw and "lat" in ne and "lng" in ne:
                geo_rectangle = {
                    "low": {"latitude": sw["lat"], "longitude": sw["lng"]},
                    "high": {"latitude": ne["lat"], "longitude": ne["lng"]},
                }

    base_queries = [q.format(neighborhood=neighborhood) for q in QUERY_TEMPLATES]
    category_queries = [
        f"{category} in {neighborhood} Calgary" for category in CATEGORY_SEEDS
    ]
    planned_queries = []
    for q in base_queries + category_queries:
        if q not in planned_queries:
            planned_queries.append(q)
    planned_queries = planned_queries[: args.max_queries]

    # Dry run prints plan and cost estimates, without API calls
    if args.dry_run:
        max_text_calls = len(planned_queries)
        max_candidates = max_text_calls * 20
        worst_case_details = max_candidates
        typical_details = min(max_results * 2, max_candidates)
        worst_cost = _estimate_cost(max_text_calls, worst_case_details)
        typical_cost = _estimate_cost(max_text_calls, typical_details)

        _print_info("\nDry run - planned queries:", verbosity)
        if verbosity != "quiet":
            for q in planned_queries:
                print(f"- {q}")
        _print_info("\nMax API call budget:", verbosity)
        _print_info(f"- Text Search calls: {max_text_calls}", verbosity)
        _print_info(
            f"- Place Details calls (worst-case): {worst_case_details}", verbosity
        )
        _print_info("\nEstimated cost:", verbosity)
        _print_info(f"- Typical: ${typical_cost:.2f}", verbosity)
        _print_info(f"- Worst-case: ${worst_cost:.2f}", verbosity)
        if worst_cost > 5:
            _print_info("Warning: worst-case estimate exceeds $5.", verbosity)
        status_path = os.path.join(project_root, OUTPUT_STATUS_FILE)
        _write_status_file(status_path, None, False, None, False, "dry run")
        return 0

    text_search_url = "https://places.googleapis.com/v1/places:searchText"
    details_url = "https://places.googleapis.com/v1/places"

    seen_place_ids = set()
    qualified = []

    counters = {
        "text_search_calls": 0,
        "place_details_calls": 0,
        "candidates_seen": 0,
        "candidates_details_fetched": 0,
        "qualified_leads": 0,
    }

    for query in planned_queries:
        if len(qualified) >= max_results:
            break

        headers = {
            "X-Goog-Api-Key": api_key,
            "X-Goog-FieldMask": "places.id,places.rating,places.userRatingCount",
        }
        payload: Dict[str, Any] = {"textQuery": query}
        if geo_rectangle:
            payload["locationRestriction"] = {"rectangle": geo_rectangle}
            if verbosity == "verbose":
                low = geo_rectangle["low"]
                high = geo_rectangle["high"]
                _print_verbose(
                    "Search restriction: rectangle bounds "
                    f"{low['latitude']:.6f},{low['longitude']:.6f} to "
                    f"{high['latitude']:.6f},{high['longitude']:.6f}",
                    verbosity,
                )
        elif geo:
            payload["locationBias"] = {
                "circle": {
                    "center": geo,
                    "radius": args.bias_radius,
                }
            }
            _print_verbose(
                f"Search bias: circle radius {args.bias_radius}m around geocode center",
                verbosity,
            )
        _print_info(f"Text Search: {query}", verbosity)
        data = _api_post_json(text_search_url, payload, headers, verbosity=verbosity)
        counters["text_search_calls"] += 1
        _sleep_jitter()

        error = data.get("error") or {}
        if error:
            status = error.get("status")
            message = error.get("message")
            if status or message:
                _print_error(
                    f"Text Search error: {status or 'ERROR'}"
                    f"{(' - ' + message) if message else ''}"
                )
            continue

        results = data.get("places", [])
        for item in results:
            if len(qualified) >= max_results:
                break

            if not isinstance(item, dict):
                continue

            place_id = item.get("id")
            if not place_id or place_id in seen_place_ids:
                continue

            seen_place_ids.add(place_id)
            counters["candidates_seen"] += 1

            # Cost-control: skip details if rating/reviews clearly below thresholds
            rating = item.get("rating")
            reviews = item.get("userRatingCount")
            if rating is not None and reviews is not None:
                if rating < args.min_rating or reviews < args.min_reviews:
                    continue

            details_headers = {
                "X-Goog-Api-Key": api_key,
                "X-Goog-FieldMask": "id,displayName,formattedAddress,rating,userRatingCount,"
                "websiteUri,nationalPhoneNumber,internationalPhoneNumber,types,googleMapsUri",
            }
            _print_verbose(f"Place Details: {place_id}", verbosity)
            details = _api_get(f"{details_url}/{place_id}", details_headers, verbosity)
            counters["place_details_calls"] += 1
            counters["candidates_details_fetched"] += 1
            _sleep_jitter()

            if not isinstance(details, dict):
                continue

            error = details.get("error") or {}
            if error:
                status = error.get("status")
                message = error.get("message")
                if status or message:
                    _print_error(
                        f"Place Details error: {status or 'ERROR'}"
                        f"{(' - ' + message) if message else ''}"
                    )
                continue

            website = details.get("websiteUri")
            if website and str(website).strip():
                continue

            rating = details.get("rating")
            reviews = details.get("userRatingCount")
            if rating is None or reviews is None:
                continue
            if rating < args.min_rating or reviews < args.min_reviews:
                continue

            display_name = details.get("displayName") or {}
            name = display_name.get("text", "")
            raw_phone_value = (
                details.get("nationalPhoneNumber")
                or details.get("internationalPhoneNumber")
                or ""
            )
            raw_phone = str(raw_phone_value) if raw_phone_value is not None else ""
            maps_url = details.get("googleMapsUri", "")
            address = details.get("formattedAddress", "")
            types = details.get("types", [])
            category = _primary_category(types)
            lead_score = _lead_score(rating, reviews)

            qualified.append(
                {
                    "Date": datetime.now().strftime("%Y-%m-%d"),
                    "Business Name": name,
                    "Primary Category": category,
                    "Phone (Raw)": raw_phone,
                    "Google Maps Link": maps_url,
                    "Rating": rating,
                    "Review Count": reviews,
                    "Lead Score": lead_score,
                    "Inclusion Reason": _inclusion_reason(rating, reviews),
                    "Street Address": address,
                    "_place_id": place_id,
                }
            )
            counters["qualified_leads"] += 1

            if len(qualified) >= max_results:
                break

    # De-dup (safety) and sort
    unique_by_id = {}
    for item in qualified:
        place_id = item.get("_place_id")
        if place_id:
            unique_by_id[place_id] = item
        else:
            fallback_key = f"{item.get('Business Name','')}|{item.get('Street Address','')}"
            unique_by_id[fallback_key] = item
    qualified = list(unique_by_id.values())
    qualified.sort(key=lambda r: (r["Lead Score"], r["Review Count"]), reverse=True)

    base_name = _sanitize_display_filename(neighborhood)
    today = datetime.now().strftime("%Y-%m-%d")
    output_dir = os.path.join(project_root, "outputs", today)
    os.makedirs(output_dir, exist_ok=True)
    existing_numbers = []
    try:
        for name in os.listdir(output_dir):
            if not name.lower().endswith(".xlsx"):
                continue
            match = re.match(rf"^{re.escape(base_name)}\s(\d{{2}})\.xlsx$", name)
            if match:
                existing_numbers.append(int(match.group(1)))
    except OSError:
        existing_numbers = []
    next_number = (max(existing_numbers) + 1) if existing_numbers else 1
    xlsx_filename = os.path.join(output_dir, f"{base_name} {next_number:02d}.xlsx")

    xlsx_ok = False

    try:
        workbook = Workbook()
        sheet = workbook.active
        if sheet is None:
            raise RuntimeError("Workbook initialization failed")
        sheet.title = "Leads"

        header_font = Font(bold=True)
        header_fill = PatternFill(fill_type="solid", fgColor="EDEDED")
        header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        wrap_columns = {"Google Maps Link", "Inclusion Reason", "Street Address"}

        sheet.append(COLUMNS)
        for col_idx, header in enumerate(COLUMNS, start=1):
            cell = sheet.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment

        for row in qualified:
            sheet.append([row.get(h, "") for h in COLUMNS])

        sheet.freeze_panes = "A2"

        for col_idx, header in enumerate(COLUMNS, start=1):
            column_letter = get_column_letter(col_idx)
            max_len = len(header)
            for row_idx in range(2, sheet.max_row + 1):
                value = sheet.cell(row=row_idx, column=col_idx).value
                value_len = len(str(value)) if value is not None else 0
                if value_len > max_len:
                    max_len = value_len

                if header in wrap_columns:
                    sheet.cell(row=row_idx, column=col_idx).alignment = Alignment(
                        wrap_text=True, vertical="top"
                    )
                else:
                    sheet.cell(row=row_idx, column=col_idx).alignment = Alignment(
                        vertical="top"
                    )

            sheet.column_dimensions[column_letter].width = max(12, min(max_len + 2, 60))

        workbook.save(xlsx_filename)
        xlsx_ok = True
    except Exception as exc:
        _print_error(f"XLSX export failed: {exc}")

    status_path = os.path.join(project_root, OUTPUT_STATUS_FILE)
    _write_status_file(
        status_path,
        None,
        False,
        os.path.abspath(xlsx_filename),
        xlsx_ok,
        "completed" if xlsx_ok else "export failed",
    )

    # Safety/cost warning after run
    cost_est = _estimate_cost(counters["text_search_calls"], counters["place_details_calls"])
    if cost_est > 5:
        _print_info(f"Warning: estimated API cost ${cost_est:.2f} exceeds $5.", verbosity)

    if verbosity != "quiet":
        print("\nRun summary")
        print(f"- Neighborhood: {neighborhood}")
        print()
        print(f"- Max results (cap): {max_results}")
        print("  - Maximum number of qualified leads to export.")
        print("  - Stops searching once this cap is reached.")
        print()
        print(f"- Queries Used: {len(planned_queries)}")
        print("  - Distinct search phrases attempted (templates + categories).")
        print("  - Capped by --max-queries.")
        print()
        print(f"- Text Search Calls: {counters['text_search_calls']}")
        print("  - Places v1 Text Search calls (one per query phrase).")
        print()
        print(f"- Place Details Calls: {counters['place_details_calls']}")
        print("  - Places v1 Get Place calls for phone, address, rating, and maps link.")
        print()
        print(f"- Candidates Scanned: {counters['candidates_seen']}")
        print()
        print(f"- Qualified Leads: {counters['qualified_leads']}")
        print()
        print("- Lead Score Rating:")
        print("  - Scores higher for better ratings and more reviews.")
        print("  - Uses diminishing returns so very large review counts do not dominate.")
        print("  - Formula: rating * ln(review_count + 1)")
        print()
    print(
        f"- Output file (XLSX): {os.path.abspath(xlsx_filename)} ({'ok' if xlsx_ok else 'failed'})"
    )

    return 0 if xlsx_ok else 1


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        _print_error("Interrupted by user.")
        sys.exit(1)
    except Exception as exc:
        _print_error(f"Unexpected error: {exc}")
        if "--verbose" in sys.argv:
            traceback.print_exc()
        sys.exit(1)
