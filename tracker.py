"""
╔══════════════════════════════════════════════════════╗
║         Neural Arc — Price Tracker v1.0              ║
║      Built by Anshul | github.com/neuralarc          ║
╚══════════════════════════════════════════════════════╝

A beginner-friendly price tracker that:
  - Scrapes product prices from any URL
  - Saves history to an Excel file
  - Sends email alerts when price drops
"""

# ── Standard library imports ──────────────────────────────────────────────────
import smtplib                        # Built-in: sends emails via SMTP protocol
import json                           # Built-in: reads/writes JSON config files
import os                             # Built-in: file/folder operations
from datetime import datetime         # Built-in: get current date and time
from email.mime.text import MIMEText  # Built-in: formats plain-text email body
from email.mime.multipart import MIMEMultipart  # Built-in: wraps multi-part emails

# ── Third-party imports (install via pip) ─────────────────────────────────────
import requests                       # pip install requests  — downloads web pages
from bs4 import BeautifulSoup         # pip install beautifulsoup4 — parses HTML
import openpyxl                       # pip install openpyxl — reads/writes Excel files
from openpyxl.styles import (         # Styling helpers for Excel cells
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter  # Converts column number → letter (1 → "A")


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 1 — CONSTANTS  (change these to match your setup)
# ══════════════════════════════════════════════════════════════════════════════

CONFIG_FILE  = "config.json"          # Where product list + settings are saved
HISTORY_FILE = "price_history.xlsx"   # Excel file that stores all tracked prices

# Colour palette used when drawing the Excel sheet
HEADER_BG   = "1E3A5F"   # Dark navy  — column headers
ALT_ROW_BG  = "EBF2FA"   # Light blue — every other data row
DROP_BG     = "C6EFCE"   # Green      — price-drop rows
RISE_BG     = "FFCCCC"   # Light red  — price-rise rows
WHITE       = "FFFFFF"


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 2 — CONFIG HELPERS  (load & save the JSON config file)
# ══════════════════════════════════════════════════════════════════════════════

def load_config() -> dict:
    """
    Reads config.json from disk.
    If the file doesn't exist yet, returns a default empty structure.
    """
    # os.path.exists() returns True if the file is already on disk
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r") as f:   # "r" = open for reading
            return json.load(f)             # json.load parses the file into a Python dict
    # First run — return a blank template so the rest of the code always
    # has something to work with
    return {
        "products": [],      # List of products the user wants to track
        "email": {
            "sender":   "",  # Gmail address that will SEND the alert
            "password": "",  # App password (not your real Gmail password!)
            "receiver": ""   # Address that will RECEIVE the alert
        }
    }


def save_config(config: dict) -> None:
    """
    Writes the config dictionary back to config.json.
    indent=2 makes the file human-readable (pretty-printed).
    """
    with open(CONFIG_FILE, "w") as f:       # "w" = open for writing (overwrites)
        json.dump(config, f, indent=2)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 3 — PRICE SCRAPER  (the heart of the tracker)
# ══════════════════════════════════════════════════════════════════════════════

# A realistic browser User-Agent so websites don't block our request.
# Many sites return 403 Forbidden if they see "python-requests/x.x.x".
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}

def scrape_price(url: str) -> float | None:
    """
    Downloads the page at `url` and tries several common CSS selectors
    to find the product price.

    Returns the price as a float (e.g. 1299.0) or None if not found.
    """
    try:
        # requests.get() downloads the raw HTML of the page
        # timeout=15 means: give up if the server takes more than 15 seconds
        response = requests.get(url, headers=HEADERS, timeout=15)

        # raise_for_status() throws an error for HTTP codes like 404, 403, 500
        response.raise_for_status()

        # BeautifulSoup parses the HTML so we can search it like a tree
        # "lxml" is a fast parsing library; "html.parser" is the built-in fallback
        soup = BeautifulSoup(response.text, "html.parser")

        # ── CSS selectors used by popular Indian / global e-commerce sites ──
        # Each string is a CSS selector; we try them one by one until one works.
        selectors = [
            # Amazon India / Global
            "span#priceblock_ourprice",
            "span#priceblock_dealprice",
            "span.a-price-whole",
            "span.a-offscreen",           # Used by Amazon's JS-rendered price
            # Flipkart
            "div._30jeq3._16Jk6d",
            "div._30jeq3",
            # Myntra
            "span.pdp-price strong",
            # Snapdeal
            "span.payBlkBig",
            # Generic patterns (works on many smaller shops)
            "span.price",
            "p.price",
            "div.price",
            "span[itemprop='price']",     # Schema.org microdata — very common
            "meta[itemprop='price']",     # Sometimes price is in a <meta> tag
            "[class*='price']",           # Any element whose class contains "price"
            "[id*='price']",              # Any element whose id contains "price"
        ]

        for selector in selectors:
            # soup.select_one() returns the FIRST matching element, or None
            element = soup.select_one(selector)
            if element:
                # For <meta> tags the price is in the "content" attribute
                raw = element.get("content") or element.get_text()

                # Clean up the text: remove ₹ £ $ commas spaces etc.
                # We keep digits and the decimal point only
                cleaned = ""
                for char in raw:
                    if char.isdigit() or char == ".":
                        cleaned += char

                # If we got something sensible, convert to float and return
                if cleaned:
                    return float(cleaned)

        # No selector matched — tell the caller we couldn't find a price
        return None

    except requests.exceptions.RequestException as e:
        # Network error, timeout, bad URL, etc.
        print(f"  [Network error] {e}")
        return None
    except ValueError:
        # float() conversion failed — price string was malformed
        return None


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 4 — EXCEL HISTORY  (read & write price_history.xlsx)
# ══════════════════════════════════════════════════════════════════════════════

def _style_header_row(ws) -> None:
    """
    Applies dark-navy background + white bold text to row 1 (the column headers).
    This is called once when a new sheet is created.
    """
    header_fill = PatternFill("solid", fgColor=HEADER_BG)  # Fill colour
    header_font = Font(bold=True, color=WHITE, name="Arial", size=11)
    center      = Alignment(horizontal="center", vertical="center")

    for cell in ws[1]:                # ws[1] = all cells in row 1
        cell.fill      = header_fill
        cell.font      = header_font
        cell.alignment = center


def _style_data_row(ws, row_num: int, is_drop: bool, is_rise: bool) -> None:
    """
    Colours a data row green (price drop), red (price rise), or alternating blue/white.
    row_num is 1-based (row 2 = first data row).
    """
    if is_drop:
        bg = DROP_BG
    elif is_rise:
        bg = RISE_BG
    elif row_num % 2 == 0:           # Even rows get a subtle blue tint
        bg = ALT_ROW_BG
    else:
        bg = WHITE

    fill = PatternFill("solid", fgColor=bg)
    for cell in ws[row_num]:
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")


def get_or_create_sheet(product_name: str):
    """
    Opens price_history.xlsx (creates it if missing) and returns the worksheet
    for `product_name`, creating the sheet if it doesn't exist yet.

    Also returns the workbook object so we can save it later.
    """
    # Load existing workbook, or create a brand-new one
    if os.path.exists(HISTORY_FILE):
        wb = openpyxl.load_workbook(HISTORY_FILE)  # Open existing file
    else:
        wb = openpyxl.Workbook()                   # Create new blank workbook
        # A new workbook always has one default sheet called "Sheet"; remove it
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]

    # Use a short version of the product name as the sheet tab title
    # Excel sheet names can't exceed 31 characters and can't contain: \ / ? * [ ]
    safe_name = product_name[:31].replace("/", "-").replace("\\", "-")

    if safe_name not in wb.sheetnames:
        # First time tracking this product — create a new sheet with headers
        ws = wb.create_sheet(safe_name)
        ws.append(["Date & Time", "Price (₹)", "Change", "Notes"])  # Header row
        _style_header_row(ws)

        # Set nice column widths so data isn't truncated
        ws.column_dimensions["A"].width = 22  # Date column
        ws.column_dimensions["B"].width = 14  # Price column
        ws.column_dimensions["C"].width = 14  # Change column
        ws.column_dimensions["D"].width = 30  # Notes column
    else:
        ws = wb[safe_name]                     # Sheet already exists — open it

    return wb, ws


def save_price_to_excel(product_name: str, price: float, notes: str = "") -> None:
    """
    Appends a new row to the product's sheet with:
      - current timestamp
      - scraped price
      - price change vs previous entry
      - optional notes (e.g. "Price alert sent!")
    """
    wb, ws = get_or_create_sheet(product_name)

    # Figure out which row we're about to write (max_row + 1)
    # ws.max_row counts all rows including the header
    next_row = ws.max_row + 1

    # ── Calculate price change ─────────────────────────────────────────────
    is_drop = is_rise = False
    change_str = "—"                  # Default: no previous data to compare

    if ws.max_row >= 2:              # At least one previous data row exists
        prev_price = ws.cell(row=ws.max_row, column=2).value  # Column B = price
        if prev_price and isinstance(prev_price, (int, float)):
            diff = price - prev_price
            if diff < 0:
                change_str = f"▼ ₹{abs(diff):,.2f}"   # Price dropped
                is_drop    = True
            elif diff > 0:
                change_str = f"▲ ₹{diff:,.2f}"          # Price rose
                is_rise    = True
            else:
                change_str = "No change"

    # ── Write the new row ──────────────────────────────────────────────────
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")  # "2025-06-01 14:30:00"
    ws.append([timestamp, price, change_str, notes])

    # ── Apply row styling ──────────────────────────────────────────────────
    _style_data_row(ws, next_row, is_drop, is_rise)

    wb.save(HISTORY_FILE)            # Always save after writing
    print(f"  ✔ Saved to {HISTORY_FILE}  (sheet: {product_name[:31]})")


def get_last_price(product_name: str) -> float | None:
    """
    Reads the most recent price for `product_name` from the Excel file.
    Returns None if no history exists yet.
    """
    if not os.path.exists(HISTORY_FILE):
        return None

    wb = openpyxl.load_workbook(HISTORY_FILE, data_only=True)
    safe_name = product_name[:31].replace("/", "-").replace("\\", "-")

    if safe_name not in wb.sheetnames:
        return None

    ws    = wb[safe_name]
    # Rows go: 1 = header, 2+ = data.  max_row is the last filled row.
    if ws.max_row < 2:
        return None

    return ws.cell(row=ws.max_row, column=2).value   # Column B = price


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 5 — EMAIL ALERTS  (uses Gmail SMTP)
# ══════════════════════════════════════════════════════════════════════════════

def send_email_alert(
    sender: str,
    password: str,
    receiver: str,
    product_name: str,
    current_price: float,
    target_price: float,
    url: str,
) -> bool:
    """
    Sends a price-drop alert email via Gmail.

    IMPORTANT — You must use a Gmail App Password, not your real password.
    Steps to get one:
      1. Go to myaccount.google.com → Security
      2. Enable 2-Step Verification
      3. Search "App passwords", create one for "Mail"
      4. Copy the 16-character password into config.json

    Returns True if sent successfully, False otherwise.
    """
    subject = f"🎉 Price Drop Alert! {product_name} is now ₹{current_price:,.2f}"

    # Build a simple HTML email body
    body = f"""
    <html><body style="font-family:Arial,sans-serif;padding:20px;">
    <h2 style="color:#1E3A5F;">🎉 Price Drop Alert — Neural Arc Price Tracker</h2>
    <table style="border-collapse:collapse;width:100%;">
      <tr style="background:#EBF2FA;">
        <td style="padding:8px;border:1px solid #ccc;"><b>Product</b></td>
        <td style="padding:8px;border:1px solid #ccc;">{product_name}</td>
      </tr>
      <tr>
        <td style="padding:8px;border:1px solid #ccc;"><b>Current Price</b></td>
        <td style="padding:8px;border:1px solid #ccc;color:green;font-size:18px;">
          ₹{current_price:,.2f}
        </td>
      </tr>
      <tr style="background:#EBF2FA;">
        <td style="padding:8px;border:1px solid #ccc;"><b>Your Target</b></td>
        <td style="padding:8px;border:1px solid #ccc;">₹{target_price:,.2f}</td>
      </tr>
      <tr>
        <td style="padding:8px;border:1px solid #ccc;"><b>Product URL</b></td>
        <td style="padding:8px;border:1px solid #ccc;">
          <a href="{url}">Click here to buy</a>
        </td>
      </tr>
    </table>
    <p style="color:#888;margin-top:20px;font-size:12px;">
      Sent by Neural Arc Price Tracker
    </p>
    </body></html>
    """

    try:
        # MIMEMultipart lets us send both plain text and HTML versions
        msg             = MIMEMultipart("alternative")
        msg["Subject"]  = subject
        msg["From"]     = sender
        msg["To"]       = receiver

        # Attach the HTML body ("html" tells email clients to render it)
        msg.attach(MIMEText(body, "html"))

        # smtplib.SMTP_SSL connects securely to Gmail on port 465
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(sender, password)         # Authenticate with Gmail
            server.sendmail(sender, receiver, msg.as_string())  # Send!

        return True

    except smtplib.SMTPAuthenticationError:
        print("  ✘ Email failed: wrong Gmail address or App Password.")
        print("    Tip: make sure you're using an App Password, not your real password.")
        return False
    except Exception as e:
        print(f"  ✘ Email error: {e}")
        return False


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 6 — CLI HELPERS  (pretty printing & input validation)
# ══════════════════════════════════════════════════════════════════════════════

def banner() -> None:
    """Prints the Neural Arc ASCII banner."""
    print("\n" + "═" * 56)
    print("  ███╗   ██╗███████╗██╗   ██╗██████╗  █████╗ ██╗       ")
    print("  ████╗  ██║██╔════╝██║   ██║██╔══██╗██╔══██╗██║       ")
    print("  ██╔██╗ ██║█████╗  ██║   ██║██████╔╝███████║██║       ")
    print("  ██║╚██╗██║██╔══╝  ██║   ██║██╔══██╗██╔══██║██║       ")
    print("  ██║ ╚████║███████╗╚██████╔╝██║  ██║██║  ██║███████╗  ")
    print("  ╚═╝  ╚═══╝╚══════╝ ╚═════╝ ╚═╝  ╚═╝╚═╝  ╚═╝╚══════╝  ")
    print("             ARC  —  Price Tracker v1.0                 ")
    print("═" * 56 + "\n")


def separator(char: str = "─", width: int = 56) -> None:
    """Prints a horizontal divider line."""
    print(char * width)


def ask(prompt: str, default: str = "") -> str:
    """
    Prompts the user for input.
    If the user just presses Enter, returns `default`.
    """
    suffix = f" [{default}]" if default else ""
    value  = input(f"  {prompt}{suffix}: ").strip()
    return value if value else default


def ask_float(prompt: str, default: float = 0.0) -> float:
    """
    Like ask() but keeps asking until the user types a valid number.
    """
    while True:
        raw = ask(prompt, str(default))
        try:
            return float(raw)
        except ValueError:
            print("  ✘ Please enter a number (e.g. 1299 or 1299.50)")


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 7 — MENU ACTIONS  (one function per menu option)
# ══════════════════════════════════════════════════════════════════════════════

def action_add_product(config: dict) -> None:
    """Menu option 1: Add a new product to track."""
    separator()
    print("  ADD A NEW PRODUCT\n")

    name   = ask("Product name (e.g. 'iPhone 15 128GB')")
    url    = ask("Product URL")
    target = ask_float("Target price (alert me when it drops below ₹)")

    if not name or not url:
        print("  ✘ Name and URL are required.")
        return

    # Each product is stored as a dict inside config["products"]
    config["products"].append({
        "name":   name,
        "url":    url,
        "target": target
    })
    save_config(config)
    print(f"\n  ✔ Added: {name}  |  Target: ₹{target:,.2f}")


def action_check_prices(config: dict) -> None:
    """Menu option 2: Scrape all products and update Excel."""
    separator()
    print("  CHECKING PRICES...\n")

    if not config["products"]:
        print("  No products added yet. Use option 1 first.")
        return

    email_cfg = config["email"]
    # We can only send emails if all three email fields are filled in
    email_ready = all([
        email_cfg.get("sender"),
        email_cfg.get("password"),
        email_cfg.get("receiver"),
    ])

    for product in config["products"]:
        name   = product["name"]
        url    = product["url"]
        target = product["target"]

        print(f"  🔍 {name}")
        print(f"     URL: {url[:60]}{'...' if len(url) > 60 else ''}")

        price = scrape_price(url)

        if price is None:
            print("  ✘ Could not scrape price. Skipping.\n")
            continue

        print(f"  💰 Current price: ₹{price:,.2f}  |  Target: ₹{target:,.2f}")

        # ── Decide whether to send an alert ───────────────────────────────
        notes = ""
        if price <= target:
            print(f"  🎉 BELOW TARGET! Sending alert...")
            if email_ready:
                sent = send_email_alert(
                    sender        = email_cfg["sender"],
                    password      = email_cfg["password"],
                    receiver      = email_cfg["receiver"],
                    product_name  = name,
                    current_price = price,
                    target_price  = target,
                    url           = url,
                )
                notes = "Alert sent!" if sent else "Alert failed"
            else:
                notes = "Below target (email not configured)"
                print("  ⚠ Email not configured — skipping alert.")

        # ── Save to Excel regardless ───────────────────────────────────────
        save_price_to_excel(name, price, notes)
        print()


def action_view_history(config: dict) -> None:
    """Menu option 3: Print price history from Excel to the terminal."""
    separator()
    print("  PRICE HISTORY\n")

    if not os.path.exists(HISTORY_FILE):
        print("  No history file found. Check prices first (option 2).")
        return

    if not config["products"]:
        print("  No products configured.")
        return

    # Let user choose a product if there are multiple
    if len(config["products"]) == 1:
        product = config["products"][0]
    else:
        print("  Which product?\n")
        for i, p in enumerate(config["products"], start=1):
            print(f"  {i}. {p['name']}")
        print()
        raw = ask("Enter number", "1")
        try:
            idx = int(raw) - 1
            product = config["products"][idx]
        except (ValueError, IndexError):
            print("  ✘ Invalid choice.")
            return

    name      = product["name"]
    safe_name = name[:31].replace("/", "-").replace("\\", "-")

    wb = openpyxl.load_workbook(HISTORY_FILE, data_only=True)
    if safe_name not in wb.sheetnames:
        print(f"  No history for '{name}' yet.")
        return

    ws = wb[safe_name]
    print(f"\n  History for: {name}\n")

    # Print header
    col_widths = [22, 14, 14, 25]
    headers    = ["Date & Time", "Price (₹)", "Change", "Notes"]
    row_str    = "  "
    for h, w in zip(headers, col_widths):
        row_str += h.ljust(w)        # ljust pads the string to width `w` with spaces
    print(row_str)
    print("  " + "─" * sum(col_widths))

    # Print data rows (skip row 1 which is the header)
    for row in ws.iter_rows(min_row=2, values_only=True):
        # values_only=True gives us the cell values directly (no Cell objects)
        row_str = "  "
        for val, w in zip(row, col_widths):
            cell = str(val) if val is not None else ""
            row_str += cell.ljust(w)
        print(row_str)

    print()


def action_list_products(config: dict) -> None:
    """Menu option 4: Show all tracked products."""
    separator()
    print("  TRACKED PRODUCTS\n")

    if not config["products"]:
        print("  No products yet. Add one with option 1.\n")
        return

    for i, p in enumerate(config["products"], start=1):
        last = get_last_price(p["name"])
        last_str = f"₹{last:,.2f}" if last else "Not checked yet"
        print(f"  {i}. {p['name']}")
        print(f"     Target  : ₹{p['target']:,.2f}")
        print(f"     Last    : {last_str}")
        print(f"     URL     : {p['url'][:60]}{'...' if len(p['url'])>60 else ''}\n")


def action_remove_product(config: dict) -> None:
    """Menu option 5: Remove a product from tracking."""
    separator()
    print("  REMOVE A PRODUCT\n")

    if not config["products"]:
        print("  No products to remove.")
        return

    for i, p in enumerate(config["products"], start=1):
        print(f"  {i}. {p['name']}")

    raw = ask("\n  Enter the number to remove (or 0 to cancel)", "0")
    try:
        idx = int(raw) - 1
    except ValueError:
        print("  ✘ Invalid input.")
        return

    if raw == "0":
        return

    if 0 <= idx < len(config["products"]):
        removed = config["products"].pop(idx)   # .pop() removes and returns the item
        save_config(config)
        print(f"\n  ✔ Removed: {removed['name']}")
    else:
        print("  ✘ Invalid number.")


def action_setup_email(config: dict) -> None:
    """Menu option 6: Configure Gmail credentials for alerts."""
    separator()
    print("  EMAIL ALERT SETUP\n")
    print("  ⚠ Use a Gmail App Password, NOT your real Gmail password.")
    print("  How to create one:")
    print("    1. Go to myaccount.google.com → Security")
    print("    2. Enable 2-Step Verification")
    print("    3. Search 'App passwords' → create for Mail")
    print("    4. Copy the 16-char password below\n")

    current = config["email"]
    sender   = ask("Sender Gmail address", current.get("sender",   ""))
    password = ask("App Password (16 chars)", current.get("password", ""))
    receiver = ask("Recipient email",        current.get("receiver", ""))

    config["email"] = {
        "sender":   sender,
        "password": password,
        "receiver": receiver
    }
    save_config(config)
    print("\n  ✔ Email settings saved.\n")

    # Offer a test email
    test = ask("Send a test email? (y/n)", "n").lower()
    if test == "y":
        sent = send_email_alert(
            sender        = sender,
            password      = password,
            receiver      = receiver,
            product_name  = "Test Product",
            current_price = 999.0,
            target_price  = 1000.0,
            url           = "https://example.com",
        )
        if sent:
            print(f"  ✔ Test email sent to {receiver}!")


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 8 — MAIN MENU LOOP
# ══════════════════════════════════════════════════════════════════════════════

def main() -> None:
    """
    Entry point: shows the banner and runs the menu in an infinite loop
    until the user chooses to quit.
    """
    banner()

    # Load (or create) the config file on startup
    config = load_config()

    while True:           # Keep showing the menu until the user quits
        separator("═")
        print("  MAIN MENU\n")
        print("  1. Add a product to track")
        print("  2. Check prices now")
        print("  3. View price history")
        print("  4. List tracked products")
        print("  5. Remove a product")
        print("  6. Setup email alerts")
        print("  7. Open price history Excel file")
        print("  0. Quit")
        separator()

        choice = ask("Choose an option", "0")

        if   choice == "1": action_add_product(config)
        elif choice == "2": action_check_prices(config)
        elif choice == "3": action_view_history(config)
        elif choice == "4": action_list_products(config)
        elif choice == "5": action_remove_product(config)
        elif choice == "6": action_setup_email(config)
        elif choice == "7":
            if os.path.exists(HISTORY_FILE):
                # 'start' is the Windows command to open a file with its default app
                os.system(f'start "" "{HISTORY_FILE}"')
            else:
                print("  No history file yet. Check prices first (option 2).")
        elif choice == "0":
            print("\n  Goodbye from Neural Arc! Happy saving 💙\n")
            break         # Exit the while loop → script ends
        else:
            print("  ✘ Invalid option. Try again.")

        input("\n  Press Enter to continue...")  # Pause before redrawing menu


# Python convention: only run main() when this file is executed directly,
# not when it's imported as a module by another script.
if __name__ == "__main__":
    main()
