import logging
import os
import time
from datetime import datetime
from typing import Any

import gspread
import requests
import schedule
from dotenv import load_dotenv
from google.oauth2.service_account import Credentials


# =============================
# Load environment variables
# =============================
load_dotenv()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOGS_DIR = os.path.join(BASE_DIR, "logs")
os.makedirs(LOGS_DIR, exist_ok=True)

API_URL = os.getenv("API_URL", "https://fakestoreapi.com/products")
SPREADSHEET_NAME = os.getenv("GOOGLE_SHEET_NAME", "Ecommerce Dashboard")
GOOGLE_SERVICE_ACCOUNT_FILE = os.getenv("GOOGLE_SERVICE_ACCOUNT_FILE", "credentials.json")
CREDENTIALS_FILE = os.path.join(BASE_DIR, GOOGLE_SERVICE_ACCOUNT_FILE)

DASHBOARD_SHEET = os.getenv("DASHBOARD_SHEET", "Dashboard")
ALL_PRODUCTS_SHEET = os.getenv("ALL_PRODUCTS_SHEET", "All Products")
TOP_RATED_SHEET = os.getenv("TOP_RATED_SHEET", "Top Rated")
EXPENSIVE_SHEET = os.getenv("EXPENSIVE_SHEET", "Expensive Products")

MIN_TOP_RATING = float(os.getenv("MIN_TOP_RATING", "4.0"))
MIN_EXPENSIVE_PRICE = float(os.getenv("MIN_EXPENSIVE_PRICE", "100"))
SCHEDULE_HOURS = int(os.getenv("SCHEDULE_HOURS", "1"))


# =============================
# Logging setup
# =============================
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[
        logging.FileHandler(os.path.join(LOGS_DIR, "app.log")),
        logging.StreamHandler()
    ],
)


# =============================
# Validation
# =============================
def validate_env() -> None:
    required = {
        "API_URL": API_URL,
        "GOOGLE_SHEET_NAME": SPREADSHEET_NAME,
        "GOOGLE_SERVICE_ACCOUNT_FILE": GOOGLE_SERVICE_ACCOUNT_FILE,
    }

    missing = [key for key, value in required.items() if not value]

    if missing:
        raise ValueError(f"Missing environment variables: {', '.join(missing)}")

    if not os.path.exists(CREDENTIALS_FILE):
        raise FileNotFoundError(
            f"Google credentials file not found: {CREDENTIALS_FILE}"
        )


# =============================
# API
# =============================
def fetch_products(max_retries: int = 3, delay_seconds: int = 2) -> list[dict[str, Any]]:
    """Fetch products from the API and sort them by price descending."""
    logging.info("Fetching products from API...")

    for attempt in range(1, max_retries + 1):
        try:
            response = requests.get(API_URL, timeout=30)
            response.raise_for_status()

            products = response.json()

            if not isinstance(products, list):
                logging.error("API response is not a list.")
                return []

            products.sort(key=lambda x: x.get("price", 0), reverse=True)
            logging.info("Fetched %s products successfully.", len(products))
            return products

        except requests.RequestException as e:
            logging.warning(
                "API request failed on attempt %s/%s: %s",
                attempt,
                max_retries,
                e,
            )
            if attempt < max_retries:
                time.sleep(delay_seconds)
            else:
                logging.error("API request failed after all retries.")
                return []
        except ValueError as e:
            logging.error("Failed to parse API JSON response: %s", e)
            return []

    return []


# =============================
# Google Sheets
# =============================
def get_client() -> gspread.Client:
    """Authenticate and return gspread client."""
    logging.info("Connecting to Google Sheets...")

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]

    creds = Credentials.from_service_account_file(
        CREDENTIALS_FILE,
        scopes=scopes,
    )

    client = gspread.authorize(creds)
    logging.info("Connected to Google Sheets successfully.")
    return client


def get_or_create_worksheet(
    spreadsheet: gspread.Spreadsheet,
    title: str,
    rows: int = 200,
    cols: int = 20,
) -> gspread.Worksheet:
    """Open a worksheet if it exists, otherwise create it. Always clear old content."""
    try:
        ws = spreadsheet.worksheet(title)
        ws.clear()
        logging.info("Opened and cleared worksheet: %s", title)
    except gspread.WorksheetNotFound:
        ws = spreadsheet.add_worksheet(title=title, rows=rows, cols=cols)
        logging.info("Created worksheet: %s", title)

    return ws


def upload_rows(ws: gspread.Worksheet, rows: list[list[Any]]) -> None:
    """Upload rows to a worksheet starting from A1."""
    if not rows:
        logging.warning("No rows to upload to worksheet: %s", ws.title)
        return

    ws.update(range_name="A1", values=rows)
    logging.info("Uploaded %s rows to worksheet: %s", len(rows), ws.title)


# =============================
# Data formatting
# =============================
def format_products_rows(products: list[dict[str, Any]]) -> list[list[Any]]:
    """Format API data into rows for Google Sheets."""
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rows = [["ID", "Title", "Price", "Category", "Rating", "Review Count", "Last Updated"]]

    for product in products:
        rating = product.get("rating", {}) or {}
        rows.append([
            product.get("id", ""),
            product.get("title", ""),
            product.get("price", 0),
            product.get("category", ""),
            rating.get("rate", 0),
            rating.get("count", 0),
            now,
        ])

    return rows


def get_top_rated_products(
    products: list[dict[str, Any]],
    min_rating: float = MIN_TOP_RATING,
) -> list[dict[str, Any]]:
    return [
        p for p in products
        if (p.get("rating", {}) or {}).get("rate", 0) >= min_rating
    ]


def get_expensive_products(
    products: list[dict[str, Any]],
    min_price: float = MIN_EXPENSIVE_PRICE,
) -> list[dict[str, Any]]:
    return [
        p for p in products
        if p.get("price", 0) >= min_price
    ]


def make_dashboard_rows(products: list[dict[str, Any]]) -> list[list[Any]]:
    total_products = len(products)
    avg_price = round(
        sum(p.get("price", 0) for p in products) / total_products,
        2,
    ) if total_products else 0

    highest_price = max((p.get("price", 0) for p in products), default=0)
    lowest_price = min((p.get("price", 0) for p in products), default=0)

    top_rated_count = sum(
        1 for p in products if (p.get("rating", {}) or {}).get("rate", 0) >= MIN_TOP_RATING
    )

    expensive_count = sum(
        1 for p in products if p.get("price", 0) >= MIN_EXPENSIVE_PRICE
    )

    categories: dict[str, int] = {}
    for product in products:
        category = product.get("category", "Unknown")
        categories[category] = categories.get(category, 0) + 1

    updated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    rows = [
        ["E-COMMERCE DASHBOARD", ""],
        ["", ""],
        ["Metric", "Value"],
        ["Total Products", total_products],
        ["Average Price", avg_price],
        ["Highest Price", highest_price],
        ["Lowest Price", lowest_price],
        [f"Top Rated Products (>= {MIN_TOP_RATING})", top_rated_count],
        [f"Expensive Products (>= ${MIN_EXPENSIVE_PRICE})", expensive_count],
        ["Last Updated", updated_at],
        ["", ""],
        ["Category", "Product Count"],
    ]

    for category, count in sorted(categories.items()):
        rows.append([category, count])

    return rows


# =============================
# Formatting
# =============================
def apply_products_formatting(ws: gspread.Worksheet, total_rows: int) -> None:
    """Apply formatting to product tables."""
    last_row = max(total_rows, 2)

    ws.freeze(rows=1)

    ws.batch_format([
        {
            "range": "A1:G1",
            "format": {
                "backgroundColor": {"red": 0.10, "green": 0.45, "blue": 0.80},
                "textFormat": {
                    "bold": True,
                    "foregroundColor": {"red": 1, "green": 1, "blue": 1},
                    "fontSize": 11,
                },
                "horizontalAlignment": "CENTER",
            },
        },
        {
            "range": f"A2:G{last_row}",
            "format": {
                "verticalAlignment": "MIDDLE",
            },
        },
        {
            "range": f"C2:C{last_row}",
            "format": {
                "numberFormat": {
                    "type": "NUMBER",
                    "pattern": "$0.00",
                },
            },
        },
        {
            "range": f"E2:F{last_row}",
            "format": {
                "horizontalAlignment": "CENTER",
            },
        },
    ])

    ws.columns_auto_resize(0, 7)
    logging.info("Applied product formatting to worksheet: %s", ws.title)


def apply_dashboard_formatting(ws: gspread.Worksheet) -> None:
    """Apply formatting to dashboard sheet."""
    ws.batch_format([
        {
            "range": "A1:B1",
            "format": {
                "backgroundColor": {"red": 0.18, "green": 0.49, "blue": 0.20},
                "textFormat": {
                    "bold": True,
                    "foregroundColor": {"red": 1, "green": 1, "blue": 1},
                    "fontSize": 16,
                },
                "horizontalAlignment": "CENTER",
            },
        },
        {
            "range": "A3:B3",
            "format": {
                "backgroundColor": {"red": 0.25, "green": 0.32, "blue": 0.71},
                "textFormat": {
                    "bold": True,
                    "foregroundColor": {"red": 1, "green": 1, "blue": 1},
                    "fontSize": 11,
                },
            },
        },
        {
            "range": "A4:A10",
            "format": {
                "backgroundColor": {"red": 0.95, "green": 0.97, "blue": 1.0},
                "textFormat": {
                    "bold": True,
                },
            },
        },
        {
            "range": "A12:B12",
            "format": {
                "backgroundColor": {"red": 0.85, "green": 0.90, "blue": 0.95},
                "textFormat": {
                    "bold": True,
                },
            },
        },
    ])

    ws.format("B5:B7", {
        "numberFormat": {
            "type": "NUMBER",
            "pattern": "$0.00",
        }
    })

    ws.columns_auto_resize(0, 2)
    logging.info("Applied dashboard formatting to worksheet: %s", ws.title)


# =============================
# Main job
# =============================
def run_dashboard_job() -> None:
    try:
        logging.info("Starting e-commerce dashboard job...")
        validate_env()

        client = get_client()
        spreadsheet = client.open(SPREADSHEET_NAME)
        logging.info("Opened spreadsheet: %s", SPREADSHEET_NAME)

        products = fetch_products()
        if not products:
            logging.warning("No products returned from API. Job stopped.")
            print("No products returned from API.")
            return

        top_rated_products = get_top_rated_products(products)
        expensive_products = get_expensive_products(products)

        dashboard_ws = get_or_create_worksheet(spreadsheet, DASHBOARD_SHEET, rows=50, cols=5)
        all_products_ws = get_or_create_worksheet(spreadsheet, ALL_PRODUCTS_SHEET, rows=300, cols=10)
        top_rated_ws = get_or_create_worksheet(spreadsheet, TOP_RATED_SHEET, rows=200, cols=10)
        expensive_ws = get_or_create_worksheet(spreadsheet, EXPENSIVE_SHEET, rows=200, cols=10)

        dashboard_rows = make_dashboard_rows(products)
        all_rows = format_products_rows(products)
        top_rows = format_products_rows(top_rated_products)
        expensive_rows = format_products_rows(expensive_products)

        upload_rows(dashboard_ws, dashboard_rows)
        upload_rows(all_products_ws, all_rows)
        upload_rows(top_rated_ws, top_rows)
        upload_rows(expensive_ws, expensive_rows)

        apply_dashboard_formatting(dashboard_ws)
        apply_products_formatting(all_products_ws, len(all_rows))
        apply_products_formatting(top_rated_ws, len(top_rows))
        apply_products_formatting(expensive_ws, len(expensive_rows))

        logging.info("E-commerce dashboard created successfully.")
        print("E-commerce dashboard created successfully.")

    except requests.RequestException as e:
        logging.exception("API request failed: %s", e)
        print(f"API request failed: {e}")
    except gspread.GSpreadException as e:
        logging.exception("Google Sheets error: %s", e)
        print(f"Google Sheets error: {e}")
    except Exception as e:
        logging.exception("Unexpected error: %s", e)
        print(f"Something went wrong: {e}")


# =============================
# Run once + scheduler
# =============================
if __name__ == "__main__":
    run_dashboard_job()

    schedule.every(SCHEDULE_HOURS).hours.do(run_dashboard_job)
    logging.info("Scheduler started. Running every %s hour(s).", SCHEDULE_HOURS)
    print(f"Scheduler started. Running every {SCHEDULE_HOURS} hour(s).")

    while True:
        schedule.run_pending()
        time.sleep(60)