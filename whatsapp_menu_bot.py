"""
WhatsApp Mess Menu Bot — Strictly for Your "Mess Menu" WhatsApp Group (v7)
==========================================================================
Built for BITSoM - Kamba Weekly Mess Menu:
• Memory-Safe Excel Parser (read_only=True streaming) — prevents Render 512 MB
  Out-Of-Memory crashes & QR-code resets when uploading weekly `.xlsx` files.
• Backup Web Uploader on the `.onrender.com` dashboard in addition to WhatsApp upload.
• Dynamic Section & Row Detector:
    - Scans all worksheets and selects the latest week's tab.
    - Dynamically locates Breakfast, Lunch, Snacks, Dinner, Food Trotters,
      Bowled Over, and Perfect Jodi regardless of row numbers or minor typos.
    - ALWAYS attaches Food Trotters & Bowled Over to LUNCH, and Perfect Jodi to DINNER.
• STRICTLY & EXCLUSIVELY operates inside the WhatsApp group named "Mess Menu".
• Automatically posts to the "Mess Menu" group in IST:
    - 06:00 AM : Breakfast
    - 11:00 AM : Lunch (including Bowled Over & Food Trotters)
    - 03:00 PM : Evening Snacks (including Jain Snack & Hot Beverage)
    - 07:00 PM : Dinner (including Perfect Jodi)
    - 09:00 AM (Mondays) : Reminder to drop the new week's Excel (.xlsx) file
"""

import argparse
import base64
from email.parser import BytesParser
from email.policy import default as email_default_policy
import gc
import hashlib
import html
import io
import json
import logging
import os
import shutil
import subprocess
import threading
import time
import urllib.request
import urllib.error
import zipfile
from datetime import datetime, date
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from zoneinfo import ZoneInfo

import openpyxl

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
TIMEZONE = ZoneInfo("Asia/Kolkata")
MENU_FILE_PATH = os.environ.get("MENU_FILE_PATH", "current_menu.xlsx")
PORT = int(os.environ.get("PORT", 10000))
TARGET_GROUP_NAME = "Mess Menu"

# Daily notification schedule (24-hour format in IST)
MEAL_SCHEDULE = {
    "breakfast": "06:00",  # 6:00 AM IST
    "lunch":     "11:00",  # 11:00 AM IST
    "snacks":    "15:00",  # 3:00 PM IST
    "dinner":    "19:00",  # 7:00 PM IST
}

# Monday reminder time (24-hour format in IST) if the new week's Excel hasn't been uploaded
MONDAY_REMINDER_TIME = "09:00"

# Include all sections & dietary items
INCLUDE_NON_VEG = True
INCLUDE_JAIN = True
INCLUDE_FOOD_TROTTERS_IN_LUNCH = True
INCLUDE_PERFECT_JODI_IN_DINNER = True
INCLUDE_BOWLED_OVER_IN_LUNCH = True

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)

DAYS_ORDER = ["MONDAY", "TUESDAY", "WEDNESDAY", "THURSDAY", "FRIDAY", "SATURDAY", "SUNDAY"]
DAY_ALIASES = {
    "mon": "MONDAY", "monday": "MONDAY",
    "tue": "TUESDAY", "tues": "TUESDAY", "tuesday": "TUESDAY",
    "wed": "WEDNESDAY", "wednesday": "WEDNESDAY",
    "thu": "THURSDAY", "thur": "THURSDAY", "thurs": "THURSDAY", "thursday": "THURSDAY",
    "fri": "FRIDAY", "friday": "FRIDAY",
    "sat": "SATURDAY", "saturday": "SATURDAY",
    "sun": "SUNDAY", "sunday": "SUNDAY",
}

MEAL_ALIASES = {
    "breakfast": "breakfast", "bf": "breakfast", "morning": "breakfast",
    "lunch": "lunch",
    "snacks": "snacks", "snack": "snacks", "evening": "snacks",
    "dinner": "dinner", "night": "dinner",
}

# Pre-loaded menu from your attached BITSoM - Kamba (16/11/26 to 22/11/26) Excel file
DEFAULT_MENU_DATA = json.loads(r"""{
  "dates": {
    "MONDAY": "23/11/26",
    "TUESDAY": "24/11/26",
    "WEDNESDAY": "25/11/26",
    "THURSDAY": "26/11/26",
    "FRIDAY": "27/11/26",
    "SATURDAY": "28/11/26",
    "SUNDAY": "29/11/26"
  },
  "day_labels": {
    "MONDAY": "MONDAY",
    "TUESDAY": "TUESDAY",
    "WEDNESDAY": "WEDNESDAY",
    "THURSDAY": "THURSDAY",
    "FRIDAY": "FRIDAY",
    "SATURDAY": "SATURDAY (not diwali menu)",
    "SUNDAY": "SUNDAY"
  },
  "meals": {
    "MONDAY": {
      "breakfast": [
        [
          "Vegetarian Mains",
          "Aloo Mutter Subji with thepla"
        ],
        [
          "Fruits",
          "Watermelon + Pineapple"
        ],
        [
          "Cereals",
          "Muesli With Milk"
        ],
        [
          "Egg Preparation (2 Nos Max)",
          "Peri Peri Omelette"
        ],
        [
          "Hot Beverage",
          "Tea And Coffee"
        ]
      ],
      "lunch": [
        [
          "Salad",
          "Maxican Chopped Salad"
        ],
        [
          "Dry Veg",
          "Soya corn masala"
        ],
        [
          "Semi Dry Veg",
          "Aloo Mutter Homestyle"
        ],
        [
          "Dal & Kadhi",
          "Dal tadka"
        ],
        [
          "Rice",
          "Jeera rice"
        ],
        [
          "Non-Veg",
          "Chicken handi"
        ],
        [
          "Indian Breads",
          "Phulka"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/curd"
        ],
        [
          "Dessert",
          "Dry fruit rose Phirni"
        ]
      ],
      "bowled_over": [],
      "food_trotters": [
        "Veg: Veg Strognaff",
        "Garlic bun & pilaf rice",
        "Non-Veg: Chicken Stroganoff"
      ],
      "snacks": [
        [
          "Evening Snacks",
          "Dabeli"
        ],
        [
          "Jain Evening Snacks",
          "Dabeli"
        ],
        [
          "Hot Beverage",
          "Hot Beverage"
        ]
      ],
      "dinner": [
        [
          "Salad",
          "Tossed Salad"
        ],
        [
          "Semi - Dry",
          "Baigan bharta"
        ],
        [
          "Dry Prep",
          "Kadai paneer"
        ],
        [
          "Rice",
          "Steamed Rice"
        ],
        [
          "Dal (Lentils)",
          "Dal Fry"
        ],
        [
          "Non Veg",
          "Egg Masala"
        ],
        [
          "Indian Breads",
          "Missi Roti"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/Chass"
        ],
        [
          "Dessert",
          "Gulab jamun"
        ]
      ],
      "perfect_jodi": [
        "Veg: Bissi Bele Bhat",
        "Tomato Rasam",
        "Non Veg: Chicken Bissi Bele Bhat"
      ]
    },
    "TUESDAY": {
      "breakfast": [
        [
          "Vegetarian Mains",
          "potato grilled cheese sandwich"
        ],
        [
          "Fruits",
          "Banana"
        ],
        [
          "Cereals",
          "Corn flakes with milk"
        ],
        [
          "Egg Preparation (2 Nos Max)",
          "boiled eggs with green chutney (lemon + onion)"
        ],
        [
          "Hot Beverage",
          "Tea And Coffee"
        ]
      ],
      "lunch": [
        [
          "Salad",
          "Chimichuri salad"
        ],
        [
          "Dry Veg",
          "Lauki Channa Dal"
        ],
        [
          "Semi Dry Veg",
          "Paneer handi lazeez"
        ],
        [
          "Dal & Kadhi",
          "masoor dal"
        ],
        [
          "Rice",
          "peas rice"
        ],
        [
          "Non-Veg",
          "Egg malvani"
        ],
        [
          "Indian Breads",
          "Chapati"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/Chaas"
        ],
        [
          "Dessert",
          "Jelebi with rabdi"
        ]
      ],
      "bowled_over": [],
      "food_trotters": [
        "Veg: Green thai curry with exotic vegetables",
        "Kaffir lime rice",
        "Non-Veg: Chicken green thai curry"
      ],
      "snacks": [
        [
          "Evening Snacks",
          "mirchi bhaji"
        ],
        [
          "Jain Evening Snacks",
          "mirchi bhaji"
        ],
        [
          "Hot Beverage",
          "Hot Beverage"
        ]
      ],
      "dinner": [
        [
          "Salad",
          "Lemony cucumber"
        ],
        [
          "Semi - Dry",
          "Gobi Tandoori"
        ],
        [
          "Dry Prep",
          "Rajma masala"
        ],
        [
          "Rice",
          "Coriander rice"
        ],
        [
          "Dal (Lentils)",
          "green moong dal"
        ],
        [
          "Non Veg",
          "Chicken Tawa Masala"
        ],
        [
          "Indian Breads",
          "Phulka"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/nimbu pani"
        ],
        [
          "Dessert",
          "red velvet pastry"
        ]
      ],
      "perfect_jodi": [
        "Veg: Amritsari chana masala",
        "Kulcha",
        "Non Veg: Amritsari chicken"
      ]
    },
    "WEDNESDAY": {
      "breakfast": [
        [
          "Vegetarian Mains",
          "Podi idli with peanut chutney & sambar"
        ],
        [
          "Fruits",
          "Watermelon + Muskmelon"
        ],
        [
          "Cereals",
          "Wheat flakes With Milk"
        ],
        [
          "Egg Preparation (2 Nos Max)",
          "Egg shakshuka"
        ],
        [
          "Hot Beverage",
          "Tea And Coffee"
        ]
      ],
      "lunch": [
        [
          "Salad",
          "Kosambari"
        ],
        [
          "Dry Veg",
          "carrot and green beans thoran"
        ],
        [
          "Semi Dry Veg",
          "Paneer ghee roast"
        ],
        [
          "Dal & Kadhi",
          "tomato pappu"
        ],
        [
          "Rice",
          "raw mango rice"
        ],
        [
          "Non-Veg",
          "Andra style chicken curry"
        ],
        [
          "Indian Breads",
          "Phulka"
        ],
        [
          "Ancillaries",
          "Papadam/pickle/Panakam"
        ],
        [
          "Dessert",
          "rice and jaggery paysam"
        ]
      ],
      "bowled_over": [],
      "food_trotters": [
        "Veg: Veg Pesto Sandwich",
        "cream of Tomato Soup",
        "Non-Veg: Chicken Pesto Sandwich"
      ],
      "snacks": [
        [
          "Evening Snacks",
          "bread pizza"
        ],
        [
          "Jain Evening Snacks",
          "bread pizza"
        ],
        [
          "Hot Beverage",
          "Hot Beverage"
        ]
      ],
      "dinner": [
        [
          "Salad",
          "Greek Salad"
        ],
        [
          "Semi - Dry",
          "Bhindi homestyle"
        ],
        [
          "Dry Prep",
          "Kofta Curry"
        ],
        [
          "Rice",
          "ghee rice with fried onion"
        ],
        [
          "Dal (Lentils)",
          "amti dal"
        ],
        [
          "Non Veg",
          "Anda Masala"
        ],
        [
          "Indian Breads",
          "Chapati"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/curd"
        ],
        [
          "Dessert",
          "lemon berry slice cake"
        ]
      ],
      "perfect_jodi": [
        "Veg: malabar biryani",
        "Boondi Raita / papad",
        "Non Veg: Chicken malabar biryani"
      ]
    },
    "THURSDAY": {
      "breakfast": [
        [
          "Vegetarian Mains",
          "Moong dal dosa with green chutney"
        ],
        [
          "Fruits",
          "Banana"
        ],
        [
          "Cereals",
          "Oats with Milk"
        ],
        [
          "Egg Preparation (2 Nos Max)",
          "Masala egg bites with green chutney"
        ],
        [
          "Hot Beverage",
          "Tea And Coffee"
        ]
      ],
      "lunch": [
        [
          "Salad",
          "Green Garden Salad"
        ],
        [
          "Dry Veg",
          "Aloo methi"
        ],
        [
          "Semi Dry Veg",
          "sabz miloni"
        ],
        [
          "Dal & Kadhi",
          "Dal panchamel"
        ],
        [
          "Rice",
          "Jeera Rice"
        ],
        [
          "Non-Veg",
          "Egg Handi Laziz"
        ],
        [
          "Indian Breads",
          "Ajwaini roti"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/Curd"
        ],
        [
          "Dessert",
          "Tiramisu pastry"
        ]
      ],
      "bowled_over": [],
      "food_trotters": [
        "Veg: Veg Creamy Peri Peri Pasta",
        "Garlic buns",
        "Non-Veg: Chicken Creamy Peri Peri Pasta"
      ],
      "snacks": [
        [
          "Evening Snacks",
          "batata vada with green chutney"
        ],
        [
          "Jain Evening Snacks",
          "batata vada with green chutney"
        ],
        [
          "Hot Beverage",
          "Hot Beverage"
        ]
      ],
      "dinner": [
        [
          "Salad",
          "Carrot beetroot salad"
        ],
        [
          "Semi - Dry",
          "Tawa Bhaji"
        ],
        [
          "Dry Prep",
          "paneer lababdar"
        ],
        [
          "Rice",
          "Coriander Rice"
        ],
        [
          "Dal (Lentils)",
          "Dal Triveni"
        ],
        [
          "Non Veg",
          "Butter chicken"
        ],
        [
          "Indian Breads",
          "Phulka"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/Chaas"
        ],
        [
          "Dessert",
          "Balushahi"
        ]
      ],
      "perfect_jodi": [
        "Veg: paneer pepper masala",
        "Malbar paratha",
        "Non Veg: pepper chicken"
      ]
    },
    "FRIDAY": {
      "breakfast": [
        [
          "Vegetarian Mains",
          "assorted paratha with curd"
        ],
        [
          "Fruits",
          "orange + Papaya"
        ],
        [
          "Cereals",
          "Wheat Flakes With Milk"
        ],
        [
          "Egg Preparation (2 Nos Max)",
          "Egg bhurji with pav"
        ],
        [
          "Hot Beverage",
          "Tea And Coffee"
        ]
      ],
      "lunch": [
        [
          "Salad",
          "pasta salad"
        ],
        [
          "Dry Veg",
          "krela homestyle"
        ],
        [
          "Semi Dry Veg",
          "Rajastani paneer"
        ],
        [
          "Dal & Kadhi",
          "achari dal"
        ],
        [
          "Rice",
          "ghee rice"
        ],
        [
          "Non-Veg",
          "Anda Curry"
        ],
        [
          "Indian Breads",
          "Chapati"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/Chaas"
        ],
        [
          "Dessert",
          "gajar halwa"
        ]
      ],
      "bowled_over": [],
      "food_trotters": [
        "Veg: veg ramen",
        "Non-Veg: Chicken ramen"
      ],
      "snacks": [
        [
          "Evening Snacks",
          "vegetable cutlet with chilli garlic spicy chutney"
        ],
        [
          "Jain Evening Snacks",
          "vegetable cutlet with chilli garlic spicy chutney"
        ],
        [
          "Hot Beverage",
          "Hot Beverage"
        ]
      ],
      "dinner": [
        [
          "Salad",
          "american corn salad"
        ],
        [
          "Semi - Dry",
          "puneri aloo"
        ],
        [
          "Dry Prep",
          "veg lababdar"
        ],
        [
          "Rice",
          "Jeera Dhaniya Rice"
        ],
        [
          "Dal (Lentils)",
          "Dahi Kadi"
        ],
        [
          "Non Veg",
          "chicken ghee roast"
        ],
        [
          "Indian Breads",
          "Chapati"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/Curd"
        ],
        [
          "Dessert",
          "Black forest pastry"
        ]
      ],
      "perfect_jodi": [
        "Veg: onion pakoda kadhi",
        "jeera rice",
        "Non Veg: Tandoori Chicken Tikka (gravy)"
      ]
    },
    "SATURDAY": {
      "breakfast": [
        [
          "Vegetarian Mains",
          "Kanda Poha With Lime & Sev + tari"
        ],
        [
          "Fruits",
          "Watermelon"
        ],
        [
          "Cereals",
          "Muesili with Milk"
        ],
        [
          "Egg Preparation (2 Nos Max)",
          "Punjabi omelette"
        ],
        [
          "Hot Beverage",
          "Tea And Coffee"
        ]
      ],
      "lunch": [
        [
          "Salad",
          "laccha pyaz"
        ],
        [
          "Dry Veg",
          "shahi paneer patiala"
        ],
        [
          "Semi Dry Veg",
          "dahi baigan"
        ],
        [
          "Dal & Kadhi",
          "dal bhukara"
        ],
        [
          "Rice",
          "matar soya pulav"
        ],
        [
          "Non-Veg",
          "chicken patiala"
        ],
        [
          "Indian Breads",
          "methi thepla"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/Mango lassi"
        ],
        [
          "Dessert",
          "motichoor laddoo"
        ]
      ],
      "bowled_over": [],
      "food_trotters": [],
      "snacks": [
        [
          "Evening Snacks",
          "aloo tikkit chole chat"
        ],
        [
          "Jain Evening Snacks",
          "aloo tikkit chole chat"
        ],
        [
          "Hot Beverage",
          "Hot Beverage"
        ]
      ],
      "dinner": [
        [
          "Salad",
          "Cucumber raita"
        ],
        [
          "Semi - Dry",
          "Mirchi Ki Salan"
        ],
        [
          "Dry Prep",
          "Aloo mattar"
        ],
        [
          "Dal (Lentils)",
          "paneer soya biryani"
        ],
        [
          "Non Veg",
          "egg tikka biryani"
        ],
        [
          "Indian Breads",
          "Chapati"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/jaljeera"
        ],
        [
          "Dessert",
          "shahi tukda"
        ]
      ],
      "perfect_jodi": [
        "Veg: methi malai matar mushroom",
        "malabar paratha",
        "Non Veg: methi malai chicken"
      ]
    },
    "SUNDAY": {
      "breakfast": [
        [
          "Vegetarian Mains",
          "paneer bhurji with pav"
        ],
        [
          "Fruits",
          "Banana"
        ],
        [
          "Cereals",
          "Oats with milk"
        ],
        [
          "Egg Preparation (2 Nos Max)",
          "French toast with maple syrup"
        ],
        [
          "Hot Beverage",
          "Tea And Coffee"
        ]
      ],
      "lunch": [
        [
          "Salad",
          "sprout salad"
        ],
        [
          "Dry Veg",
          "Lobiya Masala"
        ],
        [
          "Semi Dry Veg",
          "Lassoni ssag"
        ],
        [
          "Dal & Kadhi",
          "Jeera rice"
        ],
        [
          "Rice",
          "yellow moong dal"
        ],
        [
          "Non-Veg",
          "Murgh Simla Mirch"
        ],
        [
          "Indian Breads",
          "missi roti"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/Oranger cooler"
        ],
        [
          "Dessert",
          "Ice cream"
        ]
      ],
      "bowled_over": [],
      "food_trotters": [
        "Veg: Veg burgers",
        "potato wedges / Sweet corn soup",
        "Non-Veg: chicken burgers"
      ],
      "snacks": [
        [
          "Evening Snacks",
          "cheese chutney sandwich"
        ],
        [
          "Jain Evening Snacks",
          "cheese chutney sandwich"
        ],
        [
          "Hot Beverage",
          "Hot Beverage"
        ]
      ],
      "dinner": [
        [
          "Salad",
          "cucumber salad"
        ],
        [
          "Semi - Dry",
          "Aloo beans homestyle"
        ],
        [
          "Dry Prep",
          "matar paneer"
        ],
        [
          "Rice",
          "Steamed Rice"
        ],
        [
          "Dal (Lentils)",
          "Palak Dal"
        ],
        [
          "Non Veg",
          "Punjabi Egg Curry"
        ],
        [
          "Indian Breads",
          "Chapati"
        ],
        [
          "Ancillaries",
          "Papad/Pickle/Chaas"
        ],
        [
          "Dessert",
          "pineapple delight"
        ]
      ],
      "perfect_jodi": [
        "Veg: paneer roast",
        "set dosa",
        "Non Veg: Kerala style egg roast"
      ]
    }
  }
}""")

GITHUB_TOKEN = os.environ.get("GITHUB_TOKEN", "").strip()
BACKUP_GIST_DESC = "BITSoM Mess Menu Bot Backup (Auto-Generated)"
BACKUP_GIST_ID = os.environ.get("BACKUP_GIST_ID", "").strip()


def _github_api(method: str, path: str, payload: dict | None = None) -> dict | None:
    if not GITHUB_TOKEN:
        return None
    url = f"https://api.github.com{path}"
    data = json.dumps(payload).encode("utf-8") if payload is not None else None
    req = urllib.request.Request(url, data=data, method=method)
    req.add_header("Authorization", f"Bearer {GITHUB_TOKEN}")
    req.add_header("Accept", "application/vnd.github+json")
    req.add_header("User-Agent", "BITSoM-Menu-Bot")
    if data is not None:
        req.add_header("Content-Type", "application/json")
    with urllib.request.urlopen(req, timeout=15) as resp:
        raw = resp.read().decode("utf-8")
        return json.loads(raw) if raw else {}


def find_or_create_backup_gist() -> str | None:
    global BACKUP_GIST_ID
    if not GITHUB_TOKEN:
        return None
    if BACKUP_GIST_ID:
        return BACKUP_GIST_ID
    try:
        gists = _github_api("GET", "/gists?per_page=30") or []
        for g in gists:
            if g.get("description") == BACKUP_GIST_DESC:
                BACKUP_GIST_ID = g.get("id", "")
                return BACKUP_GIST_ID
        created = _github_api("POST", "/gists", {
            "description": BACKUP_GIST_DESC,
            "public": False,
            "files": {"bot_backup.json": {"content": "{}"}},
        })
        if created and created.get("id"):
            BACKUP_GIST_ID = created["id"]
            return BACKUP_GIST_ID
    except Exception as exc:
        logger.warning("Backup gist lookup failed: %s", exc)
    return None


BACKUP_LOCK = threading.Lock()


def _read_gist_file(file_info: dict | None) -> str:
    """Reads full content of a GitHub Gist file, fetching raw_url if truncated (>1 MB)."""
    if not file_info:
        return ""
    if file_info.get("truncated") and file_info.get("raw_url"):
        req = urllib.request.Request(file_info["raw_url"], method="GET")
        if GITHUB_TOKEN:
            req.add_header("Authorization", f"Bearer {GITHUB_TOKEN}")
        req.add_header("User-Agent", "BITSoM-Menu-Bot")
        with urllib.request.urlopen(req, timeout=30) as resp:
            return resp.read().decode("utf-8")
    return file_info.get("content", "") or ""


def restore_state_from_gist():
    """Restores wa_auth_session and current_menu.xlsx from private GitHub Gist on startup."""
    if not GITHUB_TOKEN:
        return
    try:
        gist_id = find_or_create_backup_gist()
        if not gist_id:
            return
        gist = _github_api("GET", f"/gists/{gist_id}") or {}
        files = gist.get("files", {})

        restored_session = False
        restored_menu = False

        # New compressed format (v7.1+): separate zip.b64 for session + menu_backup.b64 for Excel
        sess_b64 = _read_gist_file(files.get("session_backup.zip.b64")).strip()
        if sess_b64:
            zip_bytes = base64.b64decode(sess_b64)
            os.makedirs("./wa_auth_session", exist_ok=True)
            count = 0
            with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
                for member in zf.namelist():
                    safe_name = os.path.basename(member)
                    if not safe_name:
                        continue
                    with open(os.path.join("./wa_auth_session", safe_name), "wb") as f:
                        f.write(zf.read(member))
                    count += 1
            if count:
                restored_session = True
                add_bridge_log(f"☁️ Restored WhatsApp session ({count} files) from GitHub backup")

        menu_b64 = _read_gist_file(files.get("menu_backup.b64")).strip()
        if menu_b64:
            with open(MENU_FILE_PATH, "wb") as f:
                f.write(base64.b64decode(menu_b64))
            restored_menu = True
            add_bridge_log("☁️ Restored latest weekly Excel menu from GitHub backup")

        # Fallback for legacy bot_backup.json (using raw_url if >1 MB)
        if not restored_session and "bot_backup.json" in files:
            raw_content = _read_gist_file(files.get("bot_backup.json"))
            bundle = json.loads(raw_content) if raw_content else {}
            session_files = bundle.get("wa_auth_session", {})
            if session_files:
                os.makedirs("./wa_auth_session", exist_ok=True)
                for fname, b64_val in session_files.items():
                    safe_name = os.path.basename(fname)
                    with open(os.path.join("./wa_auth_session", safe_name), "wb") as f:
                        f.write(base64.b64decode(b64_val))
                add_bridge_log(f"☁️ Restored WhatsApp session ({len(session_files)} files) from GitHub backup")
            if not restored_menu and bundle.get("current_menu_xlsx_b64"):
                with open(MENU_FILE_PATH, "wb") as f:
                    f.write(base64.b64decode(bundle["current_menu_xlsx_b64"]))
                add_bridge_log("☁️ Restored latest weekly Excel menu from GitHub backup")
    except Exception as exc:
        add_bridge_log(f"⚠️ GitHub backup restore warning: {exc}")


_LAST_BACKUP_HASHES = {"session": None, "menu": None}


def backup_state_to_gist(force: bool = False):
    """Saves compressed wa_auth_session and current_menu.xlsx ONLY when changed (saves Render bandwidth)."""
    if not GITHUB_TOKEN:
        return
    with BACKUP_LOCK:
        try:
            gist_files = {}
            file_count = 0
            new_hashes = dict(_LAST_BACKUP_HASHES)

            if os.path.isdir("./wa_auth_session"):
                buf = io.BytesIO()
                with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                    for fname in sorted(os.listdir("./wa_auth_session")):
                        fpath = os.path.join("./wa_auth_session", fname)
                        if os.path.isfile(fpath):
                            zf.write(fpath, arcname=fname)
                            file_count += 1
                if file_count > 0:
                    zip_bytes = buf.getvalue()
                    sess_hash = hashlib.sha256(zip_bytes).hexdigest()
                    if force or sess_hash != _LAST_BACKUP_HASHES["session"]:
                        gist_files["session_backup.zip.b64"] = {
                            "content": base64.b64encode(zip_bytes).decode("ascii")
                        }
                        new_hashes["session"] = sess_hash

            if os.path.exists(MENU_FILE_PATH):
                with open(MENU_FILE_PATH, "rb") as f:
                    menu_bytes = f.read()
                menu_hash = hashlib.sha256(menu_bytes).hexdigest()
                if force or menu_hash != _LAST_BACKUP_HASHES["menu"]:
                    gist_files["menu_backup.b64"] = {
                        "content": base64.b64encode(menu_bytes).decode("ascii")
                    }
                    new_hashes["menu"] = menu_hash

            if not gist_files:
                return  # Nothing changed — skip upload to save bandwidth

            gist_id = find_or_create_backup_gist()
            if not gist_id:
                return
            gist_files["bot_backup.json"] = {
                "content": json.dumps({"updated_at": datetime.now(TIMEZONE).isoformat()})
            }
            _github_api("PATCH", f"/gists/{gist_id}", {"files": gist_files})
            _LAST_BACKUP_HASHES.update(new_hashes)
            logger.info("Backed up changed files (%s) to GitHub Gist", ", ".join(k for k in gist_files if k != "bot_backup.json"))
        except Exception as exc:
            logger.warning("GitHub backup save warning: %s", exc)


def backup_loop():
    while True:
        time.sleep(21600)  # Check every 6 hours (only uploads if changed)
        with STATE_LOCK:
            is_conn = BRIDGE_STATE["connected"]
        if is_conn and GITHUB_TOKEN:
            backup_state_to_gist()


# Shared state between Python Scheduler/Web Server and the WhatsApp QR Bridge
BRIDGE_STATE = {
    "connected": False,
    "qr_data_url": None,
    "self_jid": None,
    "group_jid": None,
    "group_name": None,
    "outbox": [],  # Queued outbound messages to send exclusively to "Mess Menu"
    "recent_logs": [],
}
STATE_LOCK = threading.Lock()


def add_bridge_log(entry: str):
    ts = datetime.now(TIMEZONE).strftime("%H:%M:%S")
    with STATE_LOCK:
        BRIDGE_STATE["recent_logs"].append(f"[{ts}] {entry}")
        if len(BRIDGE_STATE["recent_logs"]) > 25:
            BRIDGE_STATE["recent_logs"] = BRIDGE_STATE["recent_logs"][-25:]


# ---------------------------------------------------------------------------
# Dynamic Memory-Safe Excel Menu Parser (read_only=True Streaming)
# ---------------------------------------------------------------------------
def normalize_day_name(raw_cell: str) -> str:
    if not raw_cell:
        return ""
    upper = str(raw_cell).strip().upper()
    for day in DAYS_ORDER:
        if upper.startswith(day):
            return day
    return ""


def classify_section_header(label_str: str) -> str | None:
    """
    Dynamically identifies which meal/counter a section header belongs to,
    regardless of where it is placed in the sheet or minor typos:
    - Food Trotters ("Food Trotters", "Food Trottrers") -> always Lunch
    - Perfect Jodi ("Perfect Jodi", "Perfect Jodi ( Dinner)", "Perfect Jodi / Bowled Over") -> always Dinner
    - Bowled Over ("Bowled Over", "Bowled Over Lunch") -> always Lunch
    """
    if not label_str:
        return None
    s = " ".join(str(label_str).strip().lower().split())
    if "trot" in s or "totter" in s:
        return "lunch_food_trotters"
    if "jodi" in s:
        return "dinner_perfect_jodi"
    if "bowled" in s:
        return "lunch_bowled_over"
    if "breakfast" in s or "bfast" in s:
        return "breakfast"
    if "lunch" in s:
        return "lunch"
    if "snack" in s or "hi-tea" in s or "high tea" in s:
        return "snacks"
    if "dinner" in s or "supper" in s:
        return "dinner"
    return None


def is_non_veg_entry(category: str, item_text: str) -> bool:
    cat_lower = category.lower()
    item_lower = item_text.lower()
    keywords = (
        "non-veg", "non veg", "egg", "chicken", "mutton",
        "fish", "prawn", "anda", "murg", "omelette", "bhurji",
    )
    return any(k in cat_lower or k in item_lower for k in keywords)


def parse_date_cell(val) -> tuple[date | None, str]:
    if val is None:
        return None, ""
    if isinstance(val, datetime):
        return val.date(), val.strftime("%d/%m/%y")
    if isinstance(val, date):
        return val, val.strftime("%d/%m/%y")
    s = str(val).strip()
    for fmt in ("%d/%m/%y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            d = datetime.strptime(s.split()[0], fmt).date()
            return d, d.strftime("%d/%m/%y")
        except ValueError:
            continue
    return None, s


def parse_date_string(date_str: str) -> date | None:
    d_obj, _ = parse_date_cell(date_str)
    return d_obj


def is_menu_outdated(menu_data: dict, today_date: date) -> bool:
    parsed_dates = [
        d for d in (parse_date_string(v) for v in menu_data.get("dates", {}).values())
        if d is not None
    ]
    if not parsed_dates:
        return False
    return max(parsed_dates) < today_date


def _parse_single_worksheet(sheet) -> dict | None:
    """
    Streams rows from a worksheet (works with read_only=True) and caps blank
    trailing rows so bloated Excel files never exhaust Render's 512 MB RAM.
    """
    rows = []
    empty_streak = 0
    for row_idx, r in enumerate(sheet.iter_rows(min_row=1, max_row=150, max_col=12, values_only=True)):
        if r and any(cell is not None and str(cell).strip() != "" for cell in r[:10]):
            rows.append(r[:10])
            empty_streak = 0
        else:
            rows.append(())
            empty_streak += 1
            # Stop early if we already read the menu and hit 20 consecutive blank rows
            if row_idx > 25 and empty_streak >= 20:
                break

    if not rows:
        return None

    col_to_day = {}
    dates_by_day = {}
    day_labels = {}
    parsed_dates = []

    date_row = None
    for idx, r in enumerate(rows[:12]):
        if not r:
            continue
        day_matches = {
            c_i: normalize_day_name(r[c_i])
            for c_i in range(1, min(10, len(r)))
            if normalize_day_name(r[c_i])
        }
        if len(day_matches) >= 4:
            col_to_day = day_matches
            for c_i, d_k in day_matches.items():
                day_labels[d_k] = str(r[c_i]).strip()
            if idx > 0:
                date_row = rows[idx - 1]
            break

    if not col_to_day:
        return None

    if date_row:
        for c_i, d_k in col_to_day.items():
            if c_i < len(date_row) and date_row[c_i] is not None:
                d_obj, d_str = parse_date_cell(date_row[c_i])
                if d_str:
                    dates_by_day[d_k] = d_str
                if d_obj:
                    parsed_dates.append(d_obj)

    meals = {
        day: {
            "breakfast": [],
            "lunch": [],
            "bowled_over": [],
            "food_trotters": [],
            "snacks": [],
            "dinner": [],
            "perfect_jodi": [],
        }
        for day in DAYS_ORDER
    }

    current_section = None
    sub_row_counter = 0

    for row in rows:
        if not row or all(cell is None or str(cell).strip() == "" for cell in row[:10]):
            continue

        first_col = " ".join(str(row[0]).strip().split()) if row[0] is not None else ""
        day_header_count = sum(
            1 for c_i in col_to_day
            if c_i < len(row) and normalize_day_name(row[c_i]) in DAYS_ORDER
        )
        sec = classify_section_header(first_col)

        # Case 1: Section header row with MONDAY..SUNDAY across columns
        if day_header_count >= 3:
            if sec:
                current_section = sec
                sub_row_counter = 0
            continue

        # Case 2: Standalone section title row in Column A with empty cells in B..H
        non_empty_days = sum(
            1 for c_i in col_to_day
            if c_i < len(row) and row[c_i] is not None and str(row[c_i]).strip() != ""
        )
        if sec and non_empty_days == 0:
            current_section = sec
            sub_row_counter = 0
            continue

        if not current_section:
            continue

        # Case 3: Single inline row inside a meal block labeled e.g. "Bowled Over Lunch" or "Food Trotters"
        row_sec_override = classify_section_header(first_col)
        active_sec = (
            row_sec_override
            if row_sec_override in ("lunch_food_trotters", "lunch_bowled_over", "dinner_perfect_jodi")
            else current_section
        )

        sub_row_counter += 1

        for col_idx, day_key in col_to_day.items():
            if col_idx >= len(row):
                continue
            val = row[col_idx]
            if val is None or str(val).strip() == "":
                continue
            item_text = " ".join(str(val).strip().split())

            if active_sec == "breakfast":
                category = first_col or f"Item {sub_row_counter}"
                meals[day_key]["breakfast"].append((category, item_text))

            elif active_sec == "lunch":
                category = first_col or f"Item {sub_row_counter}"
                meals[day_key]["lunch"].append((category, item_text))

            elif active_sec == "lunch_bowled_over" and INCLUDE_BOWLED_OVER_IN_LUNCH:
                cat_clean = first_col if first_col.lower() not in ("bowled over", "bowled over lunch", "lunch") else ""
                label_item = f"{cat_clean}: {item_text}" if cat_clean else item_text
                meals[day_key]["bowled_over"].append(label_item)

            elif active_sec == "lunch_food_trotters":
                cat_clean = first_col if first_col.lower() not in ("food trotters", "food trottrers", "lunch") else ""
                label_item = f"{cat_clean}: {item_text}" if cat_clean else item_text
                meals[day_key]["food_trotters"].append(label_item)

            elif active_sec == "snacks":
                category = first_col or f"Snack {sub_row_counter}"
                if not INCLUDE_JAIN and "jain" in category.lower():
                    continue
                meals[day_key]["snacks"].append((category, item_text))

            elif active_sec == "dinner":
                category = first_col or f"Item {sub_row_counter}"
                meals[day_key]["dinner"].append((category, item_text))

            elif active_sec == "dinner_perfect_jodi":
                cat_clean = (
                    first_col
                    if first_col.lower() not in ("dinner", "perfect jodi", "perfect jodi ( dinner)", "perfect jodi / bowled over")
                    else ""
                )
                label_item = f"{cat_clean}: {item_text}" if cat_clean else item_text
                meals[day_key]["perfect_jodi"].append(label_item)

    max_date = max(parsed_dates) if parsed_dates else date.min
    return {
        "sheet_title": sheet.title,
        "max_date": max_date,
        "dates": dates_by_day,
        "day_labels": day_labels,
        "meals": meals,
    }


def parse_menu_excel(file_path: str) -> dict:
    """
    Streams all worksheets in read_only=True mode (constant low RAM) and selects
    the worksheet with the newest week's dates.
    """
    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    try:
        candidates = []
        for idx, name in enumerate(wb.sheetnames):
            parsed = _parse_single_worksheet(wb[name])
            if parsed is not None:
                parsed["sheet_index"] = idx
                candidates.append(parsed)
    finally:
        wb.close()
        gc.collect()

    if not candidates:
        raise ValueError("Could not find a valid Monday–Sunday menu table in the Excel file.")

    best = max(candidates, key=lambda c: (c["max_date"], c["sheet_index"]))
    return {
        "dates": best["dates"],
        "day_labels": best["day_labels"],
        "meals": best["meals"],
    }


def get_active_menu_data() -> dict:
    """Loads the latest uploaded current_menu.xlsx, or falls back to the pre-loaded Nov 16-22 menu."""
    if os.path.exists(MENU_FILE_PATH):
        try:
            return parse_menu_excel(MENU_FILE_PATH)
        except Exception as exc:
            logger.warning("Could not parse %s, using pre-loaded menu: %s", MENU_FILE_PATH, exc)
    return DEFAULT_MENU_DATA


# ---------------------------------------------------------------------------
# WhatsApp Message Formatter
# ---------------------------------------------------------------------------
def format_meal_message(menu_data: dict, day_key: str, meal_type: str) -> str:
    day_key = day_key.upper()
    meal_type = meal_type.lower()

    meal_titles = {
        "breakfast": "🌅 *BREAKFAST MENU (6:00 AM)*",
        "lunch":     "☀️ *LUNCH MENU (11:00 AM)*",
        "snacks":    "☕ *SNACKS MENU (3:00 PM)*",
        "dinner":    "🌙 *DINNER MENU (7:00 PM)*",
    }

    header = meal_titles.get(meal_type, f"🍽️ *{meal_type.upper()} MENU*")
    day_label = menu_data.get("day_labels", {}).get(day_key, day_key)
    date_str = menu_data.get("dates", {}).get(day_key, "")
    date_suffix = f" ({date_str})" if date_str else ""

    day_meals = menu_data.get("meals", {}).get(day_key, {})
    entries = day_meals.get(meal_type, [])

    lines = [f"{header}", f"📅 *{day_label}{date_suffix}*", ""]

    if not entries:
        lines.append("_No main items listed for this meal._")
    else:
        grouped = {}
        order = []
        for category, item in entries:
            if not INCLUDE_NON_VEG and is_non_veg_entry(category, item):
                continue
            if category not in grouped:
                grouped[category] = []
                order.append(category)
            if item not in grouped[category]:
                grouped[category].append(item)

        for category in order:
            items_str = " | ".join(grouped[category])
            lines.append(f"• *{category}:* {items_str}")

    if meal_type == "lunch":
        if INCLUDE_BOWLED_OVER_IN_LUNCH:
            bo_items = [
                item for item in day_meals.get("bowled_over", [])
                if INCLUDE_NON_VEG or not is_non_veg_entry("Bowled Over", item)
            ]
            if bo_items:
                lines.append("")
                lines.append("🥣 *BOWLED OVER:*")
                for item in bo_items:
                    lines.append(f"  ◦ {item}")

        if INCLUDE_FOOD_TROTTERS_IN_LUNCH:
            ft_items = [
                item for item in day_meals.get("food_trotters", [])
                if INCLUDE_NON_VEG or not is_non_veg_entry("Food Trotters", item)
            ]
            lines.append("")
            lines.append("🍴 *FOOD TROTTERS:*")
            if ft_items:
                for item in ft_items:
                    lines.append(f"  ◦ {item}")
            else:
                lines.append("  _None today_")

    if meal_type == "dinner" and INCLUDE_PERFECT_JODI_IN_DINNER:
        pj_items = [
            item for item in day_meals.get("perfect_jodi", [])
            if INCLUDE_NON_VEG or not is_non_veg_entry("Perfect Jodi", item)
        ]
        lines.append("")
        lines.append("🍛 *PERFECT JODI:*")
        if pj_items:
            for item in pj_items:
                lines.append(f"  ◦ {item}")
        else:
            lines.append("  _None today_")

    return "\n".join(lines)


def format_full_day_menu(menu_data: dict, day_key: str) -> str:
    parts = [
        format_meal_message(menu_data, day_key, meal)
        for meal in ("breakfast", "lunch", "snacks", "dinner")
    ]
    return ("\n" + "─" * 24 + "\n").join(parts)


def get_next_upcoming_meal(now_ist: datetime) -> tuple[str, str]:
    current_hm = now_ist.strftime("%H:%M")
    today_idx = now_ist.weekday()
    today_key = DAYS_ORDER[today_idx]

    for meal in ("breakfast", "lunch", "snacks", "dinner"):
        if current_hm <= MEAL_SCHEDULE[meal]:
            return today_key, meal

    tomorrow_key = DAYS_ORDER[(today_idx + 1) % 7]
    return tomorrow_key, "breakfast"


# ---------------------------------------------------------------------------
# On-Demand Query Resolver (Strictly for the "Mess Menu" Group)
# ---------------------------------------------------------------------------
def resolve_user_query(incoming_text: str, menu_data: dict, now_ist: datetime) -> str | None:
    cleaned = incoming_text.strip().lower()
    if cleaned.startswith("!"):
        cleaned = cleaned[1:].strip()
    for ch in ("?", "!", ".", ",", "'s", "’s"):
        cleaned = cleaned.replace(ch, "")
    tokens = [
        t for t in cleaned.split()
        if t not in ("please", "pls", "send", "show", "get", "what", "is", "the", "for", "of", "on")
    ]

    today_idx = now_ist.weekday()
    today_key = DAYS_ORDER[today_idx]
    tomorrow_key = DAYS_ORDER[(today_idx + 1) % 7]

    if cleaned in ("menu", "today", "todays menu", "today menu", "all", "full", "full menu"):
        return format_full_day_menu(menu_data, today_key)

    if cleaned in ("next", "now", "upcoming", "next meal"):
        d_key, m_type = get_next_upcoming_meal(now_ist)
        return format_meal_message(menu_data, d_key, m_type)

    if "food trotter" in cleaned or "trotter" in cleaned or "bowled over" in cleaned:
        return format_meal_message(menu_data, today_key, "lunch")

    if "perfect jodi" in cleaned or "jodi" in cleaned:
        return format_meal_message(menu_data, today_key, "dinner")

    if cleaned in ("help", "commands", "bot"):
        return (
            "👋 *BITSoM Mess Menu Bot (\"Mess Menu\" Group)*\n"
            "Text any of these keywords in this group:\n"
            "• *menu* or *today* — Full menu for today (all 4 meals)\n"
            "• *breakfast*, *lunch*, *snacks*, or *dinner* — Specific meal for today\n"
            "• *next* — The next upcoming meal\n"
            "• *tomorrow* (or *tomorrow lunch*) — Tomorrow's menu\n"
            "• *monday*, *thursday dinner*, etc. — Any day or meal of the week\n"
            "• Drop a `.xlsx` file here on Monday to update the week's menu!"
        )

    target_day = None
    target_meal = None

    for tok in tokens:
        if tok in ("today", "todays"):
            target_day = today_key
        elif tok in ("tomorrow", "tmrw", "tom", "tomorrows"):
            target_day = tomorrow_key
        elif tok in DAY_ALIASES:
            target_day = DAY_ALIASES[tok]
        elif tok in MEAL_ALIASES:
            target_meal = MEAL_ALIASES[tok]

    if target_day and target_meal and len(tokens) <= 4:
        return format_meal_message(menu_data, target_day, target_meal)
    if target_meal and len(tokens) <= 3:
        return format_meal_message(menu_data, today_key, target_meal)
    if target_day and len(tokens) <= 3:
        return format_full_day_menu(menu_data, target_day)

    return None


# ---------------------------------------------------------------------------
# Queue Outbound WhatsApp Message to the "Mess Menu" Group
# ---------------------------------------------------------------------------
def queue_whatsapp_message(text: str):
    with STATE_LOCK:
        BRIDGE_STATE["outbox"].append(text)
        connected = BRIDGE_STATE["connected"]
        group_jid = BRIDGE_STATE["group_jid"]
    status_note = f"target={group_jid}" if (connected and group_jid) else "waiting for 'Mess Menu' group discovery"
    add_bridge_log(f"Queued outbound message ({len(text)} chars) [{status_note}]")
    logger.info("Queued WhatsApp message (%d chars)", len(text))


# ---------------------------------------------------------------------------
# Background Daily Meal Scheduler (6 AM, 11 AM, 3 PM, 7 PM IST + Monday Reminder)
# ---------------------------------------------------------------------------
SENT_LOG_FILE = "sent_log.json"
GRACE_WINDOW_MINUTES = 20


def _hm_to_minutes(hm: str) -> int:
    h, m = hm.split(":")
    return int(h) * 60 + int(m)


def _load_sent_log() -> set[tuple[str, str]]:
    try:
        if os.path.exists(SENT_LOG_FILE):
            with open(SENT_LOG_FILE, "r", encoding="utf-8") as f:
                items = json.load(f)
            return {(str(a), str(b)) for a, b in items}
    except Exception:
        pass
    return set()


def _save_sent_log(sent_log: set[tuple[str, str]], today_str: str):
    try:
        pruned = [[d, k] for (d, k) in sent_log if d == today_str]
        with open(SENT_LOG_FILE, "w", encoding="utf-8") as f:
            json.dump(pruned, f)
    except Exception:
        pass


def scheduler_loop():
    sent_log = _load_sent_log()
    logger.info("Scheduler active in %s: %s (grace=%dm)", TIMEZONE, MEAL_SCHEDULE, GRACE_WINDOW_MINUTES)

    while True:
        now_ist = datetime.now(TIMEZONE)
        now_mins = now_ist.hour * 60 + now_ist.minute
        today_str = now_ist.strftime("%Y-%m-%d")
        day_key = DAYS_ORDER[now_ist.weekday()]

        # 1. Monday 9:00 AM Upload Reminder (with 20-min catch-up grace window)
        rem_mins = _hm_to_minutes(MONDAY_REMINDER_TIME)
        if day_key == "MONDAY" and 0 <= (now_mins - rem_mins) <= GRACE_WINDOW_MINUTES:
            rem_key = (today_str, "monday_reminder")
            if rem_key not in sent_log:
                sent_log.add(rem_key)
                _save_sent_log(sent_log, today_str)
                menu_data = get_active_menu_data()
                if is_menu_outdated(menu_data, now_ist.date()):
                    queue_whatsapp_message(
                        "⏰ *Monday Menu Reminder!*\n"
                        "Please drop this week's new Mess Menu Excel (`.xlsx`) file here in the "
                        "*Mess Menu* group so I can update your daily alerts!"
                    )

        # 2. Scheduled Meal Texts (06:00, 11:00, 15:00, 19:00 IST, with 20-min catch-up grace window)
        for meal_type, target_hm in MEAL_SCHEDULE.items():
            key = (today_str, meal_type)
            target_mins = _hm_to_minutes(target_hm)
            if 0 <= (now_mins - target_mins) <= GRACE_WINDOW_MINUTES and key not in sent_log:
                sent_log.add(key)
                _save_sent_log(sent_log, today_str)
                try:
                    menu_data = get_active_menu_data()
                    msg = format_meal_message(menu_data, day_key, meal_type)
                    queue_whatsapp_message(msg)
                except Exception as exc:
                    logger.exception("Error formatting scheduled %s menu: %s", meal_type, exc)

        time.sleep(20)


# ---------------------------------------------------------------------------
# Auto-Generated Node.js Baileys QR-Code Bridge (v5 - Memory-Safe Excel Upload)
# ---------------------------------------------------------------------------
NODE_BRIDGE_SCRIPT = r"""
let baileysPkg;
try {
    baileysPkg = require('baileys');
} catch (e) {
    baileysPkg = require('@whiskeysockets/baileys');
}
const {
    default: makeWASocket,
    useMultiFileAuthState,
    DisconnectReason,
    downloadMediaMessage,
    fetchLatestBaileysVersion,
    fetchLatestWaWebVersion,
    makeCacheableSignalKeyStore,
    Browsers
} = baileysPkg;
const QRCode = require('qrcode');
const pino = require('pino');
const http = require('http');

const PY_PORT = process.env.PORT || 10000;
const TARGET_GROUP_NAME = 'mess menu';
const processedMsgIds = new Set();
const groupSubjectCache = new Map();

let messMenuGroupJid = null;
let messMenuGroupTitle = null;
let activeSock = null;
let isConnected = false;
let isSendingOutbox = false;
let consecutiveFailures = 0;
let reconnectTimer = null;

function trackProcessedMsgId(id) {
    if (processedMsgIds.size > 400) {
        processedMsgIds.clear();
    }
    processedMsgIds.add(id);
}

function postToPython(path, payload) {
    return new Promise((resolve) => {
        const data = JSON.stringify(payload);
        const req = http.request({
            hostname: '127.0.0.1',
            port: PY_PORT,
            path: path,
            method: 'POST',
            headers: { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(data) }
        }, (res) => {
            let body = '';
            res.on('data', chunk => body += chunk);
            res.on('end', () => {
                try { resolve(JSON.parse(body)); } catch (e) { resolve({}); }
            });
        });
        req.on('error', () => resolve({}));
        req.write(data);
        req.end();
    });
}

function logToPython(msg) {
    console.log(msg);
    postToPython('/internal/log', { message: msg }).catch(() => {});
}

function withTimeout(promise, ms, label) {
    return Promise.race([
        promise,
        new Promise((_, reject) =>
            setTimeout(() => reject(new Error(label + ' timed out after ' + (ms / 1000) + 's')), ms)
        )
    ]);
}

process.on('uncaughtException', (err) => {
    logToPython('⚠️ Bridge caught exception: ' + (err?.message || String(err)));
});
process.on('unhandledRejection', (reason) => {
    logToPython('⚠️ Bridge caught rejection: ' + (reason?.message || String(reason)));
});

function unwrapMessage(m) {
    if (!m) return null;
    if (m.ephemeralMessage?.message) return unwrapMessage(m.ephemeralMessage.message);
    if (m.deviceSentMessage?.message) return unwrapMessage(m.deviceSentMessage.message);
    if (m.viewOnceMessage?.message) return unwrapMessage(m.viewOnceMessage.message);
    if (m.viewOnceMessageV2?.message) return unwrapMessage(m.viewOnceMessageV2.message);
    if (m.documentWithCaptionMessage?.message) return unwrapMessage(m.documentWithCaptionMessage.message);
    return m;
}

function extractTimestampSeconds(ts) {
    if (!ts) return 0;
    if (typeof ts === 'number') return ts;
    if (typeof ts === 'object' && typeof ts.low === 'number') return ts.low;
    const parsed = Number(ts);
    return Number.isNaN(parsed) ? 0 : parsed;
}

function isTargetGroupName(subject) {
    if (!subject) return false;
    return String(subject).trim().toLowerCase() === TARGET_GROUP_NAME;
}

async function discoverMessMenuGroup(sock) {
    try {
        const groups = await withTimeout(sock.groupFetchAllParticipating(), 15000, 'groupFetchAllParticipating');
        const allGroups = Object.values(groups || {});
        for (const g of allGroups) {
            if (g && g.id && g.subject) {
                groupSubjectCache.set(g.id, g.subject);
                if (isTargetGroupName(g.subject)) {
                    messMenuGroupJid = g.id;
                    messMenuGroupTitle = g.subject;
                    await postToPython('/internal/status', {
                        group_jid: messMenuGroupJid,
                        group_name: messMenuGroupTitle,
                    });
                    logToPython('🎯 Found target group "' + g.subject + '" (' + g.id + ')');
                    return g.id;
                }
            }
        }
        logToPython('⚠️ No WhatsApp group named "Mess Menu" found yet (checked ' + allGroups.length + ' groups).');
    } catch (err) {
        logToPython('⚠️ Group scan warning: ' + (err?.message || String(err)));
    }
    return messMenuGroupJid;
}

async function isMessMenuGroupJid(sock, remoteJid) {
    if (!remoteJid || !remoteJid.endsWith('@g.us')) return false;
    if (messMenuGroupJid && remoteJid === messMenuGroupJid) return true;

    let subject = groupSubjectCache.get(remoteJid);
    if (!subject) {
        try {
            const meta = await withTimeout(sock.groupMetadata(remoteJid), 8000, 'groupMetadata');
            if (meta && meta.subject) {
                subject = meta.subject;
                groupSubjectCache.set(remoteJid, subject);
            }
        } catch (e) {
            return false;
        }
    }

    if (isTargetGroupName(subject)) {
        messMenuGroupJid = remoteJid;
        messMenuGroupTitle = subject;
        await postToPython('/internal/status', {
            group_jid: messMenuGroupJid,
            group_name: messMenuGroupTitle,
        });
        logToPython('🎯 Locked onto target group "' + subject + '" (' + remoteJid + ')');
        return true;
    }
    return false;
}

async function sendToMessMenuGroup(text) {
    if (!activeSock || !isConnected) {
        throw new Error('WhatsApp socket is not connected right now');
    }

    if (!messMenuGroupJid) {
        await discoverMessMenuGroup(activeSock);
    }

    if (!messMenuGroupJid) {
        throw new Error('Group "Mess Menu" not found yet — please create or send a message in the "Mess Menu" group');
    }

    logToPython('⏳ Sending message (' + text.length + ' chars) to "' + (messMenuGroupTitle || 'Mess Menu') + '" (' + messMenuGroupJid + ')...');
    await withTimeout(
        activeSock.sendMessage(messMenuGroupJid, { text: '\u200B' + text }),
        15000,
        'sendMessage(Mess Menu)'
    );
    return (messMenuGroupTitle || 'Mess Menu') + ' (' + messMenuGroupJid + ')';
}

setInterval(async () => {
    if (!isConnected || !activeSock || isSendingOutbox) return;
    isSendingOutbox = true;
    try {
        const res = await postToPython('/internal/outbox_peek', {});
        if (res.messages && res.messages.length > 0) {
            for (const m of res.messages) {
                const usedTarget = await sendToMessMenuGroup(m);
                await postToPython('/internal/outbox_pop', {
                    delivered_to: usedTarget,
                    chars: m.length,
                });
            }
        }
    } catch (err) {
        logToPython('❌ Outbox delivery waiting: ' + (err?.message || String(err)));
    } finally {
        isSendingOutbox = false;
    }
}, 4000);

let cachedWaVersion = undefined;
let useBundledVersion = false;

async function startWhatsApp() {
    const { state, saveCreds } = await useMultiFileAuthState('./wa_auth_session');
    const silentLogger = pino({ level: 'silent' });

    if (!useBundledVersion && !cachedWaVersion) {
        try {
            if (typeof fetchLatestWaWebVersion === 'function') {
                const vInfo = await withTimeout(fetchLatestWaWebVersion({}), 5000, 'fetchLatestWaWebVersion');
                if (vInfo && vInfo.version) {
                    cachedWaVersion = vInfo.version;
                    logToPython('ℹ️ Using live WA Web version: ' + cachedWaVersion.join('.'));
                }
            }
        } catch (e) {}
        if (!cachedWaVersion) {
            try {
                const vInfo = await withTimeout(fetchLatestBaileysVersion(), 5000, 'fetchLatestBaileysVersion');
                cachedWaVersion = vInfo.version;
                logToPython('ℹ️ Using Baileys WA Web version: ' + cachedWaVersion.join('.'));
            } catch (e) {
                logToPython('ℹ️ Using default bundled WhatsApp Web version');
            }
        }
    }
    const waVersion = useBundledVersion ? undefined : cachedWaVersion;

    const authConfig = {
        creds: state.creds,
        keys: typeof makeCacheableSignalKeyStore === 'function'
            ? makeCacheableSignalKeyStore(state.keys, silentLogger)
            : state.keys,
    };

    const sock = makeWASocket({
        ...(waVersion ? { version: waVersion } : {}),
        auth: authConfig,
        browser: (Browsers && typeof Browsers.macOS === 'function') ? Browsers.macOS('Desktop') : ['Mac OS', 'Chrome', '121.0.6167.140'],
        logger: silentLogger,
        printQRInTerminal: true,
        syncFullHistory: false,
        keepAliveIntervalMs: 20000,
        defaultQueryTimeoutMs: 15000,
        getMessage: async () => ({ conversation: 'BITSoM Mess Menu' }),
    });
    activeSock = sock;

    sock.ev.on('creds.update', saveCreds);

    sock.ev.on('connection.update', async (update) => {
        const { connection, lastDisconnect, qr } = update;
        if (qr) {
            isConnected = false;
            consecutiveFailures = 0;
            const qrUrl = await QRCode.toDataURL(qr);
            logToPython('📱 Fresh QR code ready — please scan from Linked Devices!');
            await postToPython('/internal/status', { connected: false, qr_data_url: qrUrl });
        }
        if (connection === 'open') {
            consecutiveFailures = 0;
            const rawId = String(sock.user?.id || state.creds?.me?.id || '');
            const currentPhone = rawId.split('@')[0].split(':')[0];
            const myJid = currentPhone + '@s.whatsapp.net';
            isConnected = true;
            console.log('✅ Connected to WhatsApp:', myJid);
            await postToPython('/internal/status', {
                connected: true,
                qr_data_url: null,
                self_jid: myJid,
            });
            await discoverMessMenuGroup(sock);
        }
        if (connection === 'close') {
            isConnected = false;
            consecutiveFailures += 1;
            const code = lastDisconnect?.error?.output?.statusCode || 'unknown';
            const reasonMsg = lastDisconnect?.error?.message || 'connection closed';
            logToPython('⚠️ WhatsApp closed (code=' + code + ', attempt=' + consecutiveFailures + '): ' + reasonMsg);
            await postToPython('/internal/status', { connected: false });

            if (code === 405 || code === '405') {
                useBundledVersion = !useBundledVersion;
                logToPython('ℹ️ Switching WhatsApp Web version mode (bundled=' + useBundledVersion + ')');
                const fs = require('fs');
                try { fs.rmSync('./wa_auth_session', { recursive: true, force: true }); } catch (e) {}
            } else if (code === DisconnectReason.loggedOut || code === 401 || consecutiveFailures >= 3) {
                logToPython('🔄 Clearing stale WhatsApp session to generate a fresh QR code...');
                consecutiveFailures = 0;
                const fs = require('fs');
                try { fs.rmSync('./wa_auth_session', { recursive: true, force: true }); } catch (e) {}
            }

            const delayMs = Math.min(60000, 4000 * Math.pow(2, Math.min(consecutiveFailures, 4)));
            if (reconnectTimer) clearTimeout(reconnectTimer);
            reconnectTimer = setTimeout(startWhatsApp, delayMs);
        }
    });

    sock.ev.on('groups.upsert', async (newGroups) => {
        for (const g of (newGroups || [])) {
            if (g && g.id && g.subject) {
                groupSubjectCache.set(g.id, g.subject);
                if (isTargetGroupName(g.subject)) {
                    messMenuGroupJid = g.id;
                    messMenuGroupTitle = g.subject;
                    await postToPython('/internal/status', {
                        group_jid: messMenuGroupJid,
                        group_name: messMenuGroupTitle,
                    });
                    logToPython('🎯 Detected new target group "' + g.subject + '" (' + g.id + ')');
                }
            }
        }
    });

    sock.ev.on('groups.update', async (updates) => {
        for (const u of (updates || [])) {
            if (u && u.id && u.subject) {
                groupSubjectCache.set(u.id, u.subject);
                if (isTargetGroupName(u.subject)) {
                    messMenuGroupJid = u.id;
                    messMenuGroupTitle = u.subject;
                    await postToPython('/internal/status', {
                        group_jid: messMenuGroupJid,
                        group_name: messMenuGroupTitle,
                    });
                    logToPython('🎯 Updated target group "' + u.subject + '" (' + u.id + ')');
                }
            }
        }
    });

    sock.ev.on('messages.upsert', async ({ messages, type }) => {
        if (type !== 'notify' && type !== 'append') return;

        for (const msg of messages) {
            try {
                if (!msg.message || !msg.key) continue;
                const msgId = msg.key.id;
                if (!msgId || processedMsgIds.has(msgId)) continue;

                const msgTs = extractTimestampSeconds(msg.messageTimestamp);
                const nowSec = Math.floor(Date.now() / 1000);
                if (msgTs > 0 && (nowSec - msgTs) > 120) continue;

                const remoteJid = msg.key.remoteJid || '';
                if (!remoteJid.endsWith('@g.us')) continue;

                const isTargetGroup = await isMessMenuGroupJid(sock, remoteJid);
                if (!isTargetGroup) continue;

                const content = unwrapMessage(msg.message);
                if (!content) continue;

                const text = (
                    content.conversation ||
                    content.extendedTextMessage?.text ||
                    content.imageMessage?.caption ||
                    content.documentMessage?.caption ||
                    ''
                ).trim();

                if (text.startsWith('\u200B')) {
                    trackProcessedMsgId(msgId);
                    continue;
                }

                trackProcessedMsgId(msgId);

                // 1. Check if an Excel (.xlsx) document was dropped into the "Mess Menu" group
                const doc = content.documentMessage;
                if (doc && (doc.fileName?.endsWith('.xlsx') || doc.mimetype?.includes('spreadsheet') || doc.mimetype?.includes('excel'))) {
                    const fileLen = Number(doc.fileLength || 0);
                    if (fileLen > 8 * 1024 * 1024) {
                        await sock.sendMessage(remoteJid, { text: '\u200B❌ Excel file is too large (> 8 MB).' });
                        continue;
                    }
                    logToPython('📥 Downloading Excel file "' + (doc.fileName || 'menu.xlsx') + '"...');
                    const msgForDownload = { key: msg.key, message: content };
                    const buffer = await withTimeout(
                        downloadMediaMessage(
                            msgForDownload,
                            'buffer',
                            {},
                            { logger: silentLogger, reuploadRequest: sock.updateMediaMessage }
                        ),
                        25000,
                        'downloadMediaMessage'
                    );
                    const res = await postToPython('/internal/upload_xlsx', {
                        filename: doc.fileName || 'menu.xlsx',
                        b64: buffer.toString('base64'),
                        remote_jid: remoteJid,
                    });
                    if (res.reply) {
                        await withTimeout(
                            sock.sendMessage(remoteJid, { text: '\u200B' + res.reply }),
                            15000,
                            'sendMessage(excel_reply)'
                        );
                        logToPython('✅ Sent Excel update confirmation to "Mess Menu" group');
                    }
                    continue;
                }

                // 2. Handle text query inside the "Mess Menu" group
                if (text) {
                    const res = await postToPython('/internal/query', {
                        text: text,
                        remote_jid: remoteJid,
                    });
                    if (res.reply) {
                        await withTimeout(
                            sock.sendMessage(remoteJid, { text: '\u200B' + res.reply }),
                            15000,
                            'sendMessage(query_reply)'
                        );
                        logToPython('✅ Delivered reply for "' + text + '" to "Mess Menu" group');
                    }
                }
            } catch (err) {
                logToPython('❌ Group message handler error: ' + (err?.message || String(err)));
            }
        }
    });
}

startWhatsApp();
"""


def start_node_qr_bridge():
    """Writes wa_bridge.js, installs Baileys if needed, and supervises the WhatsApp QR bridge."""
    with open("wa_bridge.js", "w", encoding="utf-8") as f:
        f.write(NODE_BRIDGE_SCRIPT.strip())

    if not os.path.exists("node_modules/baileys"):
        logger.info("Installing latest WhatsApp bridge packages (baileys, qrcode, pino)...")
        subprocess.run(
            ["npm", "install", "--no-audit", "--no-fund", "baileys@latest", "qrcode", "pino"],
            check=False,
        )

    while True:
        logger.info("Starting WhatsApp QR-Code Bridge process...")
        add_bridge_log("🚀 Starting WhatsApp QR bridge process (v7 — Persistent Backup + Memory-Safe Excel + 'Mess Menu' Group)...")
        # Cap Node V8 heap to 220 MB so Render's 512 MB container never OOM-crashes
        proc = subprocess.Popen(["node", "--max-old-space-size=220", "wa_bridge.js"])
        with STATE_LOCK:
            BRIDGE_STATE["node_proc"] = proc
        exit_code = proc.wait()
        with STATE_LOCK:
            BRIDGE_STATE["connected"] = False
        add_bridge_log(f"⚠️ WhatsApp bridge exited (code {exit_code}), restarting in 3s...")
        time.sleep(1)


def save_and_validate_excel_bytes(raw_bytes: bytes) -> tuple[bool, str]:
    """Validates an uploaded .xlsx in a temp file before replacing current_menu.xlsx."""
    tmp_path = MENU_FILE_PATH.replace(".xlsx", ".tmp.xlsx") if MENU_FILE_PATH.endswith(".xlsx") else (MENU_FILE_PATH + ".tmp.xlsx")
    with open(tmp_path, "wb") as f:
        f.write(raw_bytes)
    try:
        menu_data = parse_menu_excel(tmp_path)
        shutil.move(tmp_path, MENU_FILE_PATH)
        dates_info = ", ".join(
            f"{d[:3].title()}: {menu_data['dates'].get(d, 'N/A')}"
            for d in DAYS_ORDER if d in menu_data.get("dates", {})
        )
        return True, dates_info or "Mon–Sun"
    except Exception as exc:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        return False, str(exc)


# ---------------------------------------------------------------------------
# Web Dashboard & Internal Bridge Server
# ---------------------------------------------------------------------------
class BotWebServer(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        return  # Keep console logs clean

    def do_HEAD(self):
        self.send_response(200)
        self.send_header("Content-Type", "text/plain")
        self.end_headers()

    def do_GET(self):
        if self.path == "/health":
            self.send_response(200)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(b"OK")
            return

        if self.path.startswith("/reset-session"):
            add_bridge_log("🔄 Manual WhatsApp session reset requested from dashboard...")
            try:
                with STATE_LOCK:
                    BRIDGE_STATE["connected"] = False
                    BRIDGE_STATE["qr_data_url"] = None
                    proc = BRIDGE_STATE.get("node_proc")
                if proc is not None and proc.poll() is None:
                    proc.kill()
                    proc.wait(timeout=3)
                shutil.rmtree("./wa_auth_session", ignore_errors=True)
            except Exception as exc:
                add_bridge_log(f"Reset error: {exc}")
            self.send_response(302)
            self.send_header("Location", "/?reset=1")
            self.end_headers()
            return

        if self.path == "/send-test":
            now_ist = datetime.now(TIMEZONE)
            d_key, m_type = get_next_upcoming_meal(now_ist)
            menu_data = get_active_menu_data()
            queue_whatsapp_message(
                "✅ *Test Alert from Your BITSoM Mess Bot!*\n\n" +
                format_meal_message(menu_data, d_key, m_type)
            )
            self.send_response(302)
            self.send_header("Location", "/?sent=1")
            self.end_headers()
            return

        now_ist = datetime.now(TIMEZONE)
        today_key = DAYS_ORDER[now_ist.weekday()]
        menu_data = get_active_menu_data()
        today_preview = html.escape(format_full_day_menu(menu_data, today_key))

        with STATE_LOCK:
            connected = BRIDGE_STATE["connected"]
            qr_url = BRIDGE_STATE["qr_data_url"]
            self_jid = BRIDGE_STATE["self_jid"] or ""
            group_jid = BRIDGE_STATE["group_jid"] or ""
            group_name = BRIDGE_STATE["group_name"] or ""
            logs_list = list(BRIDGE_STATE["recent_logs"])
            outbox_count = len(BRIDGE_STATE["outbox"])

        logs_html = html.escape("\n".join(logs_list)) if logs_list else "No messages processed yet."
        banner = ""
        if "sent=1" in self.path:
            banner = (
                '<div style="background:#dbeafe;color:#1e40af;padding:12px;border-radius:8px;margin-bottom:16px;">'
                '📨 <b>Test message queued for "Mess Menu" group!</b> Watch the Activity Log below (refresh in 5 seconds) to see delivery confirmation.'
                '</div>'
            )
        elif "uploaded=1" in self.path:
            banner = (
                '<div style="background:#dcfce7;color:#166534;padding:12px;border-radius:8px;margin-bottom:16px;">'
                '✅ <b>Weekly Excel menu updated from dashboard!</b> Today\'s preview below is now refreshed.'
                '</div>'
            )
        elif "upload_err=1" in self.path:
            banner = (
                '<div style="background:#fee2e2;color:#991b1b;padding:12px;border-radius:8px;margin-bottom:16px;">'
                '❌ <b>Could not read that file.</b> Please make sure it is a valid <code>.xlsx</code> Excel menu file.'
                '</div>'
            )
        elif "reset=1" in self.path:
            banner = (
                '<div style="background:#fef9c3;color:#854d0e;padding:12px;border-radius:8px;margin-bottom:16px;">'
                '🔄 <b>Session cleared!</b> Generating a fresh QR code now — wait ~5–10 seconds for the page to auto-refresh.'
                '</div>'
            )

        if connected:
            group_badge = (
                f'🎯 <b>Target Group Locked:</b> "{html.escape(group_name)}" (<code>{html.escape(group_jid)}</code>)'
                if group_jid
                else '⚠️ <b>Target Group Not Found Yet:</b> Make sure you have a WhatsApp group named exactly <b>Mess Menu</b> and send any message in it!'
            )
            status_html = f"""
            <div style="background:#dcfce7;color:#166534;padding:16px;border-radius:10px;margin-bottom:20px;">
                <strong>🟢 Connected to WhatsApp! (v7 — Persistent Backup + Memory-Safe + "Mess Menu" Group)</strong> ({html.escape(self_jid)})<br>
                {group_badge}<br>
                <small><b>Pending in Outbox: {outbox_count}</b></small><br><br>
                Open your <b>"Mess Menu"</b> WhatsApp group and text <code>menu</code>, <code>breakfast</code>, <code>lunch</code>, <code>snacks</code>, <code>dinner</code>, or <code>next</code>!<br><br>
                <a href="/send-test" style="display:inline-block;background:#16a34a;color:#fff;text-decoration:none;padding:10px 16px;border-radius:8px;font-weight:600;">📲 Send Test Menu to "Mess Menu" Group Now</a>
            </div>
            """
        elif qr_url:
            status_html = f"""
            <div style="background:#fef9c3;color:#854d0e;padding:20px;border-radius:10px;margin-bottom:20px;text-align:center;">
                <strong>📱 Scan this QR Code with your Phone to Link Your WhatsApp:</strong><br>
                <small>Open WhatsApp → Settings / Menu → <b>Linked Devices</b> → <b>Link a Device</b></small><br><br>
                <img src="{qr_url}" style="width:260px;height:260px;border:4px solid #fff;border-radius:12px;box-shadow:0 4px 12px rgba(0,0,0,0.1);" />
                <p><small>Page refreshes automatically every 8 seconds...</small></p>
            </div>
            <script>setTimeout(() => location.reload(), 8000);</script>
            """
        else:
            status_html = """
            <div style="background:#e0f2fe;color:#075985;padding:16px;border-radius:10px;margin-bottom:20px;">
                ⏳ Reconnecting to WhatsApp / Generating QR code... (Page refreshes every 5 seconds)<br><br>
                <a href="/reset-session" style="display:inline-block;background:#0284c7;color:#fff;text-decoration:none;padding:8px 14px;border-radius:8px;font-weight:600;font-size:13px;">🔄 Stuck? Reset Session &amp; Get New QR</a>
            </div>
            <script>setTimeout(() => location.reload(), 5000);</script>
            """

        page = f"""<!DOCTYPE html>
<html>
<head>
    <meta charset="utf-8">
    <title>BITSoM Mess Menu WhatsApp Bot (v7)</title>
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <style>
        body {{ font-family: system-ui, -apple-system, sans-serif; max-width: 680px; margin: 30px auto; padding: 0 16px; background: #f8fafc; color: #0f172a; }}
        .card {{ background: #fff; padding: 24px; border-radius: 14px; box-shadow: 0 2px 10px rgba(0,0,0,0.06); margin-bottom: 20px; }}
        pre {{ background: #f1f5f9; padding: 16px; border-radius: 10px; white-space: pre-wrap; font-size: 14px; line-height: 1.5; }}
        code {{ background: #e2e8f0; padding: 2px 6px; border-radius: 4px; }}
        .btn {{ background:#0284c7; color:#fff; border:none; padding:10px 16px; border-radius:8px; font-weight:600; cursor:pointer; }}
    </style>
</head>
<body>
    <div class="card">
        <h2 style="margin-top:0;">🍽️ BITSoM Mess Menu Bot (v7 — Persistent Backup + Memory-Safe + "Mess Menu" Group)</h2>
        {banner}
        {status_html}
        <p><b>Daily Schedule (IST):</b> Breakfast 06:00 AM • Lunch 11:00 AM • Snacks 03:00 PM • Dinner 07:00 PM • Monday Upload Reminder 09:00 AM</p>
        <p style="font-size:13px;color:#475569;"><b>Cloud Session Backup:</b> {"🟢 Enabled (GitHub Gist Auto-Restore)" if GITHUB_TOKEN else "⚪ Off (Set <code>GITHUB_TOKEN</code> in Render Environment to survive restarts)"}</p>
        <form method="POST" action="/upload-web" enctype="multipart/form-data" style="margin-top:16px;padding-top:14px;border-top:1px solid #e2e8f0;">
            <b>📤 Update Menu from Browser (Optional):</b><br>
            <small>You can drop the <code>.xlsx</code> file in WhatsApp OR upload it directly here:</small><br><br>
            <input type="file" name="menu_file" accept=".xlsx" required />
            <button type="submit" class="btn">Upload .xlsx</button>
        </form>
    </div>
    <div class="card">
        <h3 style="margin-top:0;">🔍 Recent Bot Activity Log</h3>
        <pre>{logs_html}</pre>
    </div>
    <div class="card">
        <h3 style="margin-top:0;">📅 Today's Loaded Menu Preview ({today_key})</h3>
        <pre>{today_preview}</pre>
    </div>
</body>
</html>"""
        body = page.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_POST(self):
        if self.path == "/upload-web":
            try:
                content_type = self.headers.get("Content-Type", "")
                length = int(self.headers.get("Content-Length", 0))
                raw_body = self.rfile.read(length)
                header_bytes = ("Content-Type: " + content_type + chr(13) + chr(10) + "MIME-Version: 1.0" + chr(13) + chr(10) + chr(13) + chr(10)).encode("utf-8")
                parsed_msg = BytesParser(policy=email_default_policy).parsebytes(header_bytes + raw_body)
                uploaded_bytes = None
                if parsed_msg.is_multipart():
                    for part in parsed_msg.iter_parts():
                        if part.get_param("name", header="content-disposition") == "menu_file":
                            uploaded_bytes = part.get_payload(decode=True)
                            break
                if uploaded_bytes:
                    ok, info = save_and_validate_excel_bytes(uploaded_bytes)
                    if ok:
                        add_bridge_log(f"✅ Updated weekly Excel menu via web dashboard ({info})")
                        threading.Thread(target=backup_state_to_gist, daemon=True).start()
                        self.send_response(302)
                        self.send_header("Location", "/?uploaded=1")
                        self.end_headers()
                        return
            except Exception as exc:
                add_bridge_log(f"Web upload error: {exc}")
            self.send_response(302)
            self.send_header("Location", "/?upload_err=1")
            self.end_headers()
            return

        length = int(self.headers.get("Content-Length", 0))
        raw = self.rfile.read(length).decode("utf-8") if length else "{}"
        data = json.loads(raw) if raw else {}
        response_payload = {}

        if self.path == "/internal/status":
            with STATE_LOCK:
                if "connected" in data:
                    BRIDGE_STATE["connected"] = bool(data["connected"])
                if "qr_data_url" in data:
                    BRIDGE_STATE["qr_data_url"] = data["qr_data_url"]
                if "self_jid" in data and data["self_jid"]:
                    BRIDGE_STATE["self_jid"] = data["self_jid"]
                if "group_jid" in data and data["group_jid"]:
                    BRIDGE_STATE["group_jid"] = data["group_jid"]
                if "group_name" in data and data["group_name"]:
                    BRIDGE_STATE["group_name"] = data["group_name"]
            if data.get("connected"):
                add_bridge_log(f"Connected to WhatsApp ({data.get('self_jid')})")
                threading.Thread(target=backup_state_to_gist, daemon=True).start()
            elif "connected" in data and not data.get("connected") and not data.get("qr_data_url"):
                add_bridge_log("WhatsApp connection closed, reconnecting...")

        elif self.path == "/internal/log":
            msg = data.get("message", "")
            if msg:
                add_bridge_log(msg)

        elif self.path == "/internal/outbox_peek":
            with STATE_LOCK:
                msgs = list(BRIDGE_STATE["outbox"][:1])
            response_payload = {"messages": msgs}

        elif self.path == "/internal/outbox_pop":
            with STATE_LOCK:
                if BRIDGE_STATE["outbox"]:
                    BRIDGE_STATE["outbox"].pop(0)
            delivered_to = data.get("delivered_to", "Mess Menu")
            chars = data.get("chars", 0)
            add_bridge_log(f"✅ Delivered outbound message ({chars} chars) -> {delivered_to}")

        elif self.path == "/internal/query":
            text = data.get("text", "")
            r_jid = data.get("remote_jid", "")
            menu_data = get_active_menu_data()
            reply = resolve_user_query(text, menu_data, datetime.now(TIMEZONE))
            if reply:
                add_bridge_log(f"Received query '{text}' in 'Mess Menu' ({r_jid}) -> Replied ({len(reply)} chars)")
            response_payload = {"reply": reply}

        elif self.path == "/internal/upload_xlsx":
            try:
                raw_bytes = base64.b64decode(data.get("b64", ""))
                ok, info = save_and_validate_excel_bytes(raw_bytes)
                if ok:
                    add_bridge_log(f"✅ Updated weekly Excel menu from 'Mess Menu' group ({info})")
                    threading.Thread(target=backup_state_to_gist, daemon=True).start()
                    response_payload = {
                        "reply": (
                            f"✅ *Weekly Menu Updated!*\n"
                            f"📅 Dates loaded: {info}\n\n"
                            f"Daily alerts set for 6:00 AM, 11:00 AM, 3:00 PM, and 7:00 PM IST in *Mess Menu*."
                        )
                    }
                else:
                    add_bridge_log(f"Excel upload parse error: {info}")
                    response_payload = {"reply": f"❌ Could not read Excel file: {info}"}
            except Exception as exc:
                add_bridge_log(f"Excel upload error: {exc}")
                response_payload = {"reply": f"❌ Could not read Excel file: {exc}"}

        out = json.dumps(response_payload).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(out)))
        self.end_headers()
        self.wfile.write(out)


# ---------------------------------------------------------------------------
# CLI Entrypoint
# ---------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="BITSoM Mess Menu WhatsApp Bot (Mess Menu Group Only)")
    parser.add_argument("--file", help="Optional path to a .xlsx menu file to load")
    parser.add_argument("--preview", choices=DAYS_ORDER + ["ALL"], help="Preview formatted WhatsApp messages")
    parser.add_argument("--query", help="Test an on-demand query (e.g. 'today', 'thursday dinner')")
    args = parser.parse_args()

    if args.file and os.path.exists(args.file):
        if os.path.abspath(args.file) != os.path.abspath(MENU_FILE_PATH):
            shutil.copyfile(args.file, MENU_FILE_PATH)

    if args.preview:
        menu_data = get_active_menu_data()
        days_to_show = DAYS_ORDER if args.preview == "ALL" else [args.preview]
        for d in days_to_show:
            print(format_full_day_menu(menu_data, d))
            print("\n" + "=" * 40 + "\n")
        return

    if args.query:
        menu_data = get_active_menu_data()
        print(resolve_user_query(args.query, menu_data, datetime.now(TIMEZONE)))
        return

    # Restore saved WhatsApp session & weekly menu from private GitHub Gist (if GITHUB_TOKEN is set)
    restore_state_from_gist()

    # Start daily IST scheduler thread
    threading.Thread(target=scheduler_loop, daemon=True).start()

    # Start periodic GitHub Gist backup thread
    threading.Thread(target=backup_loop, daemon=True).start()

    # Start Node.js Baileys QR-Code bridge in background
    threading.Thread(target=start_node_qr_bridge, daemon=True).start()

    logger.info("Web Dashboard & QR page running on http://0.0.0.0:%d", PORT)
    ThreadingHTTPServer(("0.0.0.0", PORT), BotWebServer).serve_forever()


if __name__ == "__main__":
    main()
