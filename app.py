"""Streamlit application for the Smart Complaint Structuring System."""

from __future__ import annotations

from base64 import b64encode
from datetime import datetime, timedelta
import hashlib
import hmac
from io import BytesIO
import json
import os
from pathlib import Path
import secrets
import sys
from textwrap import dedent
import time

import pandas as pd
import streamlit as st
try:
    import win32clipboard  # type: ignore[import-not-found]
except ImportError:  # pragma: no cover - only hit on non-Windows deploy targets
    win32clipboard = None

from smart_complaint import ComplaintExtractor
from smart_complaint.card_device_locations import CARD_DEVICE_LOCATION_OPTIONS
from smart_complaint.schema import INPUT_FIELD_GROUPS, OUTPUT_COLUMNS, SERIALIZED_DESCRIPTION_FIELDS
from smart_complaint.utils import (
    clean_text,
    create_template_dataframe,
    dataframe_to_csv_bytes,
    dataframe_to_excel_bytes,
    has_value,
    normalize_date,
)
from smart_complaint.validators import build_quality_report, summarize_quality, validate_record


st.set_page_config(
    page_title="Smart Complaint Structuring System",
    layout="wide",
)

APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
BUNDLE_DIR = APP_DIR / "_internal" if getattr(sys, "frozen", False) else APP_DIR
ASSET_DIR = BUNDLE_DIR / "assets"
IMAGE_DIR = ASSET_DIR / "images"
FONT_DIR = ASSET_DIR / "fonts"
CONFIG_DIR = APP_DIR / "config"
LOCAL_STATE_DIR = Path(os.environ.get("LOCALAPPDATA") or APP_DIR) / "SmartComplaintStructuringSystem"
AUTH_CONFIG_PATH = CONFIG_DIR / "approved_users.json"
ACCESS_REQUESTS_PATH = CONFIG_DIR / "access_requests.json"
AUTH_SESSIONS_PATH = LOCAL_STATE_DIR / "auth_sessions.json"
AUTH_SESSION_COOKIE_NAME = "scs_auth"
AUTH_SESSION_DURATION_HOURS = 12
PASSWORD_HASH_ITERATIONS = 240_000

CNB_WEB_LOGO_PATH = IMAGE_DIR / "CNB-logo-on-web.jpg"
LOGIN_GATE_BACKGROUND_PATH = IMAGE_DIR / "login-gate-background.png"
STRUCTURED_DROPDOWN_OPTIONS = {
    "Gender": ["M", "F"],
    "Category": ["Bakong", "Card Issue", "Customer Services", "IB/CIB"],
    "Sub Category": ["ATM", "IB Function Issue", "KHQR", "Turn Around Time"],
    "Complaint Level": ["Critical", "High", "Medium", "Low"],
}
MAIN_ISSUE_OPTIONS = [
    "Bakong",
    "Phone Topup",
    "Bill Payment",
    "Remittance",
    "Mobile App",
    "Card",
    "IB/CIB",
    "Customer Service",
    "Marketing",
    "Other",
]
BANK_OPTIONS = sorted(
    [
        "Sathapana Bank Plc",
        "Canadia Bank",
        "Vattanac Bank",
        "Cambodia Post Bank",
        "Acleda Bank Plc.",
        "KB Prasac Bank Plc",
        "Wing Bank (Cambodia) Plc",
        "AMK Microfinance Institution Plc",
        "Prince Bank",
        "SpeedPay PLC",
        "Foreign Trade Bank of Cambodia",
        "Chip Mong Commercial Bank Plc.",
        "Phnom Penh Commercial Bank Plc",
        "Bank for Investment and Development of Cambodia",
        "Phillip Bank",
        "ABA Bank",
        "Woori Bank Plc.",
        "TrueMoney Cambodia",
        "Chief Bank",
        "LOLC (Cambodia) Plc.",
        "Hattha Bank",
        "E-MONEY PAYMENT SOLUTIONS PLC",
        "Cambodian Public Bank",
        "Maybank (Cambodia) Plc",
        "Ly Hour Pay Pro Plc",
        "iPay88 (CAMBODIA) PLC.",
        "Shinhan Bank",
        "Amret Plc.",
        "Cool Cash Plc",
        "Cambodia Asia Bank",
        "Asia Wei Luy",
        "BIC(CAMBODIA) Bank PLC.",
        "SBI Lyhour Bank",
        "APD Bank",
        "MOHANOKOR MFI Plc",
        "Hong Leong Bank",
        "Oriental Bank",
        "RHB Bank",
        "Pipay",
        "Bank of China",
        "Bred Bank",
        "U-Pay Digital Plc.",
        "BongLoy Payments PLC",
        "Agricultural and Rural Development Bank",
        "Cathay United Bank",
        "CIMB Bank",
        "ICBC Bank",
        "Sacombank Cambodia",
        "Lanton Pay",
        "Heng Feng (Cambodia) Bank PLC",
        "First Commercial Bank",
        "J Trust Royal Bank",
        "Panda Commercial Bank Plc",
        "MB BANK (CAMBODIA) PLC.",
        "Union Commercial Bank Plc.",
        "DGB Bank",
        "Bridge Bank",
        "Alpha Commercial Bank",
        "Darasakor Pay",
        "KESS INNOVATION PLC.",
        "CCU Commercial Bank Plc.",
        "Oversea Bank.",
    ],
    key=str.lower,
)
MB_VERSION_OPTIONS = ["MBv3", "MBv5"]
RECEIVING_CHANNEL_OPTIONS = ["MB", "OTC", "CIB", "IBD", "Branch", "Other"]
REMITTANCE_CHANNEL_OPTIONS = ["MB", "OTC", "CIB", "IBD"]
COMPLAINT_LEVEL_OPTIONS = STRUCTURED_DROPDOWN_OPTIONS["Complaint Level"]
CURRENCY_OPTIONS = ["USD", "KHR", "THB", "VND"]
MOBILE_OPERATOR_OPTIONS = ["Smart", "Cellard", "Metfone", "QB", "Seatel", "Other"]
BILLER_NAME_OPTIONS = [
    "EDC",
    "Water supply",
    "wifi & Internet payment",
    "Education fee",
    "Charity & donation",
    "Insurance",
    "Real Estate",
    "Public Service",
    "Medical",
    "Credit Card",
    "General Bill",
    "Trading & Distribution",
    "Finance & Investment",
    "Membership & Subscription",
]
BAKONG_TYPE_OPTIONS = ["KHQR", "Transfer"]
BAKONG_ISSUE_TYPE_OPTIONS = [
    "Failed to send out",
    "Successfully sent out but receiver didn't receive",
    "Didn't receive from other bank",
    "Double sent out",
    "Double receiving",
    "Late Credit",
]
REMITTANCE_TYPE_OPTIONS = [
    "MoneyGram",
    "Oversea Transfer",
    "Local Transfer",
    "Within Bank Transfer",
    "Own Account Transfer",
    "Other",
]
MOBILE_APP_ISSUE_OPTIONS = [
    "OTP Failure",
    "App Maintenance / Connection",
    "App Function Issued",
    "App Activate Issue",
    "E-Commerce(X - Pay)",
    "App Login Issue",
    "Message Error",
]
PHONE_OS_OPTIONS = ["IOS", "Andriod", "Huawei"]
CARD_DEVICE_OPTIONS = ["ATM", "CRM", "VTM", "SEM", "POS", "E-Commerce"]
CARD_ATM_LOCATION_DEVICES = tuple(CARD_DEVICE_LOCATION_OPTIONS.keys())
CARD_TYPE_OPTIONS = [
    "Visa Dibite Card",
    "UPI Dibite Card",
    "Visa Credit Card",
    "Master Credit Card",
    "Infinit card",
    "Elite card",
    "ATM Card",
]
CARD_ISSUE_TYPE_OPTIONS = [
    "Card Capture",
    "Cash Dispute",
    "POS Dispute",
    "POS Machine Issue",
    "Online Payment Dispute",
    "Card Issue",
    "Forget Card Only",
    "ATM Machine",
    "CRM Machine",
    "VTM Machine",
    "SEM Machine",
]
IB_CIB_ISSUE_OPTIONS = ["IB/CIB User Maintenance", "Token Error", "CIB Function issue", "IB Function Issue", "Other"]
CUSTOMER_SERVICE_ISSUE_OPTIONS = [
    "Staffs Behavior",
    "Customer Relationship",
    "Turnaround Time",
    "Knowledge/Human Error",
    "branch look & Feel",
    "Other",
]
CUSTOMER_SERVICE_BRANCH_OPTIONS = [
    "Main Branch",
    "Olympic",
    "Sihanouk Ville",
    "Battambang",
    "Kampong Cham",
    "Charles De Gaulle",
    "Pailin",
    "Siem Reap",
    "POIPET",
    "Kampot",
    "Sorya",
    "Banteay Meanchey",
    "Pochentong",
    "Takhmao",
    "Kampong Chhnang",
    "Neak Loeung",
    "Stat Chas",
    "Sovanna",
    "Phsar Leu",
    "Kbal Thnal",
    "Chenla",
    "Phsar Heng Ly",
    "Tuol Kork",
    "Pursat",
    "Suon Ousahakam",
    "Chbar Ampov",
    "Takeo",
    "Kratie",
    "Suong",
    "Memut",
    "Thmor Kol",
    "Skun",
    "Bavet",
    "Maung Russey",
    "Kambol",
    "Kampong Thom",
    "Koh Kong",
    "Stung Treng",
    "Kampong Speu",
    "Ratanakiri",
    "Santhor mok",
    "Tuol Svay Prey",
    "Tuol Tumpoung",
    "Vimean Ekareach",
    "Chak Angre",
    "Prey Nup",
    "Toek Thla",
    "PreK Leap",
    "Preah Vihear",
]
MARKETING_ISSUE_OPTIONS = ["Issued with Website", "Promotion/Campaign", "Other"]
OTHER_ISSUE_OPTIONS = ["Fee & Charge", "Term & Conditioni", "Document & Requirement", "Loan Process", "ETC Usage", "Other"]
ISSUE_FORM_CONFIGS = {
    "Bakong": {
        "category": "Bakong",
        "fields": [
            {"field": "Gender", "label": "Gender", "kind": "select", "options": STRUCTURED_DROPDOWN_OPTIONS["Gender"]},
            {"field": "_Receiving Channel", "label": "Receiving Channel", "kind": "select", "options": RECEIVING_CHANNEL_OPTIONS, "text_label": "Receiving Channel"},
            {"field": "Sub Category", "label": "Bakong Type", "kind": "select", "options": BAKONG_TYPE_OPTIONS},
            {"field": "Sender Bank", "label": "Sender Bank", "kind": "select", "options": BANK_OPTIONS},
            {"field": "Receiver Bank", "label": "Receiver Bank", "kind": "select", "options": BANK_OPTIONS},
            {"field": "Transaction Amount", "label": "Transaction Amount", "kind": "text"},
            {"field": "Currency", "label": "Currency", "kind": "select", "options": CURRENCY_OPTIONS},
            {"field": "Trxn Ref", "label": "Transaction Ref No", "kind": "text"},
            {"field": "Hash Ref", "label": "Hash Ref No", "kind": "text"},
            {"field": "Complaint Level", "label": "Complaint Level", "kind": "select", "options": COMPLAINT_LEVEL_OPTIONS},
            {"field": "Card Issue Type", "label": "Issue Type", "kind": "select", "options": BAKONG_ISSUE_TYPE_OPTIONS},
            {"field": "Account number", "label": "Account Number", "kind": "text"},
            {"field": "Trxn Date", "label": "Transaction Date", "kind": "text"},
            {"field": "MB version", "label": "MB Version", "kind": "select", "options": MB_VERSION_OPTIONS},
            {"field": "Remark", "label": "Remark", "kind": "textarea"},
        ],
    },
    "Phone Topup": {
        "category": "Phone Topup",
        "fields": [
            {"field": "Gender", "label": "Gender", "kind": "select", "options": STRUCTURED_DROPDOWN_OPTIONS["Gender"]},
            {"field": "_Receiving Channel", "label": "Receiving Channel", "kind": "select", "options": RECEIVING_CHANNEL_OPTIONS, "text_label": "Receiving Channel"},
            {"field": "Biller Name", "label": "Mobile Operator", "kind": "select", "options": MOBILE_OPERATOR_OPTIONS},
            {"field": "Transaction Amount", "label": "Transaction Amount", "kind": "text"},
            {"field": "Currency", "label": "Currency", "kind": "select", "options": CURRENCY_OPTIONS},
            {"field": "Trxn Ref", "label": "Transaction Ref No", "kind": "text"},
            {"field": "Remark", "label": "Remark", "kind": "textarea"},
            {"field": "Complaint Level", "label": "Complaint Level", "kind": "select", "options": COMPLAINT_LEVEL_OPTIONS},
            {"field": "Account number", "label": "Account Number", "kind": "text"},
            {"field": "Trxn Date", "label": "Transaction Date", "kind": "text"},
            {"field": "Phone Number", "label": "Phone Number", "kind": "text"},
            {"field": "MB version", "label": "MB Version", "kind": "select", "options": MB_VERSION_OPTIONS},
        ],
    },
    "Bill Payment": {
        "category": "Bill Payment",
        "fields": [
            {"field": "Gender", "label": "Gender", "kind": "select", "options": STRUCTURED_DROPDOWN_OPTIONS["Gender"]},
            {"field": "_Receiving Channel", "label": "Receiving Channel", "kind": "select", "options": RECEIVING_CHANNEL_OPTIONS, "text_label": "Receiving Channel"},
            {"field": "Biller Name", "label": "Biller Name", "kind": "select", "options": BILLER_NAME_OPTIONS},
            {"field": "Transaction Amount", "label": "Transaction Amount", "kind": "text"},
            {"field": "Currency", "label": "Currency", "kind": "select", "options": CURRENCY_OPTIONS},
            {"field": "Trxn Ref", "label": "Transaction Ref No", "kind": "text"},
            {"field": "Remark", "label": "Remark", "kind": "textarea"},
            {"field": "Complaint Level", "label": "Complaint Level", "kind": "select", "options": COMPLAINT_LEVEL_OPTIONS},
            {"field": "Account number", "label": "Account Number", "kind": "text"},
            {"field": "Trxn Date", "label": "Transaction Date", "kind": "text"},
            {"field": "MB version", "label": "MB Version", "kind": "select", "options": MB_VERSION_OPTIONS},
        ],
    },
    "Remittance": {
        "category": "Remittance",
        "fields": [
            {"field": "Gender", "label": "Gender", "kind": "select", "options": STRUCTURED_DROPDOWN_OPTIONS["Gender"]},
            {"field": "_Receiving Channel", "label": "Receiving Channel", "kind": "select", "options": RECEIVING_CHANNEL_OPTIONS, "text_label": "Receiving Channel"},
            {"field": "Sub Category", "label": "Remittance Type", "kind": "select", "options": REMITTANCE_TYPE_OPTIONS},
            {"field": "Sender Bank", "label": "Sender Bank", "kind": "select", "options": BANK_OPTIONS},
            {"field": "Receiver Bank", "label": "Receiver Bank", "kind": "select", "options": BANK_OPTIONS},
            {"field": "Transaction Amount", "label": "Transaction Amount", "kind": "text"},
            {"field": "Currency", "label": "Currency", "kind": "select", "options": CURRENCY_OPTIONS},
            {"field": "Trxn Ref", "label": "Transaction Ref", "kind": "text"},
            {"field": "Remark", "label": "Remark", "kind": "textarea"},
            {"field": "Complaint Level", "label": "Complaint Level", "kind": "select", "options": COMPLAINT_LEVEL_OPTIONS},
            {"field": "_Channel", "label": "Channel", "kind": "select", "options": REMITTANCE_CHANNEL_OPTIONS, "text_label": "Channel"},
            {"field": "Trxn Date", "label": "Transaction Date", "kind": "text"},
            {"field": "Account number", "label": "Account Number", "kind": "text"},
        ],
    },
    "Mobile App": {
        "category": "Mobile App",
        "fields": [
            {"field": "Gender", "label": "Gender", "kind": "select", "options": STRUCTURED_DROPDOWN_OPTIONS["Gender"]},
            {"field": "_Receiving Channel", "label": "Receiving Channel", "kind": "select", "options": RECEIVING_CHANNEL_OPTIONS, "text_label": "Receiving Channel"},
            {"field": "Sub Category", "label": "Issue Type", "kind": "select", "options": MOBILE_APP_ISSUE_OPTIONS},
            {"field": "Phone OS", "label": "Phone OS", "kind": "select", "options": PHONE_OS_OPTIONS},
            {"field": "Remark", "label": "Remark", "kind": "textarea"},
            {"field": "Complaint Level", "label": "Complaint Level", "kind": "select", "options": COMPLAINT_LEVEL_OPTIONS},
            {"field": "MB version", "label": "MB Version", "kind": "select", "options": MB_VERSION_OPTIONS},
            {"field": "Phone Model", "label": "Phone Model", "kind": "text"},
            {"field": "Trxn Date", "label": "Issue Date", "kind": "text"},
            {"field": "MB App version", "label": "App Version", "kind": "text"},
        ],
    },
    "Card": {
        "category": "Card Issue",
        "fields": [
            {"field": "Gender", "label": "Gender", "kind": "select", "options": STRUCTURED_DROPDOWN_OPTIONS["Gender"]},
            {"field": "_Receiving Channel", "label": "Receiving Channel", "kind": "select", "options": RECEIVING_CHANNEL_OPTIONS, "text_label": "Receiving Channel"},
            {"field": "Card Issue Type", "label": "Issue Type", "kind": "select", "options": CARD_ISSUE_TYPE_OPTIONS},
            {"field": "Remark", "label": "Remark", "kind": "textarea"},
            {"field": "Complaint Level", "label": "Complaint Level", "kind": "select", "options": COMPLAINT_LEVEL_OPTIONS},
            {"field": "Sub Category", "label": "Device", "kind": "select", "options": CARD_DEVICE_OPTIONS},
            {"field": "Biller Name", "label": "Merchant / Website", "kind": "text"},
            {"field": "Transaction Amount", "label": "Transaction Amount", "kind": "text"},
            {"field": "Currency", "label": "Currency", "kind": "select", "options": CURRENCY_OPTIONS},
            {"field": "Trxn Ref", "label": "Transaction Ref", "kind": "text"},
            {"field": "Account number", "label": "Account Number", "kind": "text"},
            {"field": "Trxn Date", "label": "Issue Date", "kind": "text"},
            {"field": "Card Type", "label": "Card Type", "kind": "select", "options": CARD_TYPE_OPTIONS},
            {"field": "ATM location", "label": "ATM Location / ATM ID", "kind": "select", "options": []},
        ],
    },
    "IB/CIB": {
        "category": "IB/CIB",
        "fields": [
            {"field": "Gender", "label": "Gender", "kind": "select", "options": STRUCTURED_DROPDOWN_OPTIONS["Gender"]},
            {"field": "_Receiving Channel", "label": "Receiving Channel", "kind": "select", "options": RECEIVING_CHANNEL_OPTIONS, "text_label": "Receiving Channel"},
            {"field": "Sub Category", "label": "Issue Type", "kind": "select", "options": IB_CIB_ISSUE_OPTIONS},
            {"field": "Remark", "label": "Remark", "kind": "textarea"},
            {"field": "Complaint Level", "label": "Complaint Level", "kind": "select", "options": COMPLAINT_LEVEL_OPTIONS},
            {"field": "Account number", "label": "Account Number", "kind": "text"},
            {"field": "Trxn Date", "label": "Issue Date", "kind": "text"},
        ],
    },
    "Customer Service": {
        "category": "Customer Service",
        "fields": [
            {"field": "Gender", "label": "Gender", "kind": "select", "options": STRUCTURED_DROPDOWN_OPTIONS["Gender"]},
            {"field": "_Receiving Channel", "label": "Receiving Channel", "kind": "select", "options": RECEIVING_CHANNEL_OPTIONS, "text_label": "Receiving Channel"},
            {"field": "Remark", "label": "Remark", "kind": "textarea"},
            {"field": "Complaint Level", "label": "Complaint Level", "kind": "select", "options": COMPLAINT_LEVEL_OPTIONS},
            {"field": "Location", "label": "Branch", "kind": "select", "options": CUSTOMER_SERVICE_BRANCH_OPTIONS},
            {"field": "Sub Category", "label": "Issue Type", "kind": "select", "options": CUSTOMER_SERVICE_ISSUE_OPTIONS},
            {"field": "Trxn Date", "label": "Issue Date", "kind": "text"},
        ],
    },
    "Marketing": {
        "category": "Marketing",
        "fields": [
            {"field": "Gender", "label": "Gender", "kind": "select", "options": STRUCTURED_DROPDOWN_OPTIONS["Gender"]},
            {"field": "_Receiving Channel", "label": "Receiving Channel", "kind": "select", "options": RECEIVING_CHANNEL_OPTIONS, "text_label": "Receiving Channel"},
            {"field": "Sub Category", "label": "Issue Type", "kind": "select", "options": MARKETING_ISSUE_OPTIONS},
            {"field": "Remark", "label": "Remark", "kind": "textarea"},
            {"field": "Complaint Level", "label": "Complaint Level", "kind": "select", "options": COMPLAINT_LEVEL_OPTIONS},
            {"field": "Account number", "label": "Account Number", "kind": "text"},
            {"field": "Trxn Date", "label": "Issue Date", "kind": "text"},
        ],
    },
    "Other": {
        "category": "Other",
        "fields": [
            {"field": "Gender", "label": "Gender", "kind": "select", "options": STRUCTURED_DROPDOWN_OPTIONS["Gender"]},
            {"field": "_Receiving Channel", "label": "Receiving Channel", "kind": "select", "options": RECEIVING_CHANNEL_OPTIONS, "text_label": "Receiving Channel"},
            {"field": "Sub Category", "label": "Issue Type", "kind": "select", "options": OTHER_ISSUE_OPTIONS},
            {"field": "Remark", "label": "Remark", "kind": "textarea"},
            {"field": "Complaint Level", "label": "Complaint Level", "kind": "select", "options": COMPLAINT_LEVEL_OPTIONS},
            {"field": "Account number", "label": "Account Number", "kind": "text"},
            {"field": "Trxn Date", "label": "Issue Date", "kind": "text"},
        ],
    },
}


@st.cache_resource(show_spinner=False)
def build_local_font_face_css() -> str:
    font_specs = [
        ("PlusJakarta Text", FONT_DIR / "PlusJakartaText-Regular.ttf", 400),
        ("PlusJakarta Text", FONT_DIR / "PlusJakartaText-Bold.ttf", 700),
        ("Avenir", FONT_DIR / "Avenir-Light-07.ttf", 300),
        ("Avenir", FONT_DIR / "Avenir-Book-01.ttf", 400),
        ("Avenir", FONT_DIR / "Avenir-Medium-09.ttf", 500),
        ("Avenir", FONT_DIR / "Avenir-Heavy-05.ttf", 900),
    ]

    css_blocks: list[str] = []
    for family, path, weight in font_specs:
        if not path.exists():
            continue
        encoded_font = b64encode(path.read_bytes()).decode("ascii")
        css_blocks.append(
            dedent(
                f"""
                @font-face {{
                    font-family: "{family}";
                    src: url("data:font/ttf;base64,{encoded_font}") format("truetype");
                    font-weight: {weight};
                    font-style: normal;
                    font-display: swap;
                }}
                """
            ).strip()
        )
    return "\n\n".join(css_blocks)


def get_local_image_data_uri(path: Path) -> str:
    if not path.exists():
        return ""
    suffix = path.suffix.lower()
    mime = "image/png" if suffix == ".png" else "image/jpeg"
    encoded_image = b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{encoded_image}"


def get_cnb_logo_data_uri() -> str:
    return get_local_image_data_uri(CNB_WEB_LOGO_PATH)


def get_login_background_data_uri() -> str:
    return get_local_image_data_uri(LOGIN_GATE_BACKGROUND_PATH)


def render_auth_screen_background() -> None:
    background_uri = get_login_background_data_uri()
    if not background_uri:
        return
    st.markdown(
        f"""
        <style>
        .stApp {{
            background:
                linear-gradient(140deg, rgba(9, 18, 44, 0.62) 0%, rgba(33, 25, 57, 0.56) 42%, rgba(196, 20, 35, 0.34) 100%),
                url("{background_uri}") 56% center / cover fixed no-repeat !important;
        }}

        .block-container {{
            max-width: 1320px;
            min-height: calc(100vh - 4.5rem);
            padding-top: 1.35rem;
            padding-bottom: 1.35rem;
            display: flex;
            flex-direction: column;
            justify-content: center;
        }}

        .stApp [data-testid="stHeader"] {{
            background: rgba(248, 246, 242, 0.46);
            backdrop-filter: blur(12px);
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def get_auth_visual_background_style() -> str:
    background_uri = get_login_background_data_uri()
    if not background_uri:
        return ""
    return ""


def hash_password_value(password: str, salt_hex: str | None = None) -> tuple[str, str]:
    salt = bytes.fromhex(salt_hex) if salt_hex else secrets.token_bytes(16)
    password_hash = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt,
        PASSWORD_HASH_ITERATIONS,
    )
    return salt.hex(), password_hash.hex()


def build_user_record(username: str, password: str, display_name: str, role: str = "admin") -> dict[str, str | bool]:
    salt_hex, password_hash = hash_password_value(password)
    return {
        "username": username.strip(),
        "display_name": display_name.strip() or username.strip(),
        "role": role,
        "active": True,
        "salt": salt_hex,
        "password_hash": password_hash,
    }


def load_approved_users() -> tuple[dict[str, dict[str, str | bool]], str | None]:
    if not AUTH_CONFIG_PATH.exists():
        return {}, None

    try:
        payload = json.loads(AUTH_CONFIG_PATH.read_text(encoding="utf-8"))
    except Exception as exc:
        return {}, f"Could not read approved users file: {exc}"

    users: dict[str, dict[str, str | bool]] = {}
    for item in payload.get("users", []):
        username = str(item.get("username", "")).strip()
        if not username:
            continue
        users[username.lower()] = {
            "username": username,
            "display_name": str(item.get("display_name", username)).strip() or username,
            "role": str(item.get("role", "user")).strip() or "user",
            "active": bool(item.get("active", True)),
            "salt": str(item.get("salt", "")).strip(),
            "password_hash": str(item.get("password_hash", "")).strip(),
        }
    return users, None


def save_approved_users(users: list[dict[str, str | bool]]) -> None:
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    AUTH_CONFIG_PATH.write_text(json.dumps({"users": users}, indent=2), encoding="utf-8")


def load_access_requests() -> tuple[dict[str, dict[str, str]], str | None]:
    if not ACCESS_REQUESTS_PATH.exists():
        return {}, None

    try:
        payload = json.loads(ACCESS_REQUESTS_PATH.read_text(encoding="utf-8"))
    except Exception as exc:
        return {}, f"Could not read access request file: {exc}"

    requests: dict[str, dict[str, str]] = {}
    for item in payload.get("requests", []):
        staff_id = str(item.get("staff_id", "")).strip()
        if not staff_id:
            continue
        requests[staff_id.lower()] = {
            "staff_id": staff_id,
            "requested_at": str(item.get("requested_at", "")).strip(),
        }
    return requests, None


def save_access_requests(requests: list[dict[str, str]]) -> None:
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    ACCESS_REQUESTS_PATH.write_text(json.dumps({"requests": requests}, indent=2), encoding="utf-8")


def load_auth_sessions() -> tuple[dict[str, dict[str, str]], str | None]:
    if not AUTH_SESSIONS_PATH.exists():
        return {}, None

    try:
        payload = json.loads(AUTH_SESSIONS_PATH.read_text(encoding="utf-8"))
    except Exception as exc:
        return {}, f"Could not read auth sessions file: {exc}"

    sessions: dict[str, dict[str, str]] = {}
    for item in payload.get("sessions", []):
        token = str(item.get("token", "")).strip()
        username = str(item.get("username", "")).strip()
        expires_at = str(item.get("expires_at", "")).strip()
        if not token or not username or not expires_at:
            continue
        sessions[token] = {
            "token": token,
            "username": username,
            "expires_at": expires_at,
        }
    return sessions, None


def save_auth_sessions(sessions: list[dict[str, str]]) -> None:
    LOCAL_STATE_DIR.mkdir(parents=True, exist_ok=True)
    AUTH_SESSIONS_PATH.write_text(json.dumps({"sessions": sessions}, indent=2), encoding="utf-8")


def prune_auth_sessions() -> dict[str, dict[str, str]]:
    sessions, _ = load_auth_sessions()
    now = datetime.now()
    kept: dict[str, dict[str, str]] = {}
    for token, record in sessions.items():
        expires_at = str(record.get("expires_at", "")).strip()
        try:
            expiry = datetime.fromisoformat(expires_at)
        except ValueError:
            continue
        if expiry > now:
            kept[token] = record
    if len(kept) != len(sessions):
        save_auth_sessions(sorted(kept.values(), key=lambda item: item["expires_at"]))
    return kept


def create_auth_session(username: str) -> str:
    sessions = prune_auth_sessions()
    token = secrets.token_urlsafe(32)
    expires_at = (datetime.now() + timedelta(hours=AUTH_SESSION_DURATION_HOURS)).isoformat()
    sessions[token] = {
        "token": token,
        "username": username.strip(),
        "expires_at": expires_at,
    }
    save_auth_sessions(sorted(sessions.values(), key=lambda item: item["expires_at"]))
    return token


def remove_auth_session(token: str | None) -> None:
    if not token:
        return
    sessions, _ = load_auth_sessions()
    if token in sessions:
        sessions.pop(token, None)
        save_auth_sessions(sorted(sessions.values(), key=lambda item: item["expires_at"]))


def clear_auth_session_reference() -> None:
    try:
        if AUTH_SESSION_COOKIE_NAME in st.query_params:
            del st.query_params[AUTH_SESSION_COOKIE_NAME]
    except Exception:
        pass


def get_auth_cookie_token() -> str | None:
    try:
        token = st.query_params.get(AUTH_SESSION_COOKIE_NAME)
    except Exception:
        return None
    if isinstance(token, list):
        token = token[0] if token else None
    return str(token).strip() if token else None


def persist_auth_cookie_and_reload(token: str) -> None:
    st.query_params[AUTH_SESSION_COOKIE_NAME] = token
    st.rerun()


def clear_auth_cookie_and_reload() -> None:
    clear_auth_session_reference()
    st.rerun()


def restore_auth_user_from_cookie() -> dict[str, str] | None:
    token = get_auth_cookie_token()
    if not token:
        return None

    sessions = prune_auth_sessions()
    record = sessions.get(token)
    if not record:
        clear_auth_session_reference()
        return None

    approved_users, _ = load_approved_users()
    user = approved_users.get(str(record.get("username", "")).strip().lower())
    if not user or not user.get("active"):
        remove_auth_session(token)
        clear_auth_session_reference()
        return None

    restored_user = {
        "username": str(user["username"]),
        "display_name": str(user["display_name"]),
        "role": str(user["role"]),
    }
    st.session_state["auth_user"] = restored_user
    st.session_state["auth_session_token"] = token
    return restored_user


def normalize_staff_id(value: str) -> str:
    return clean_text(value).replace(" ", "")


def upsert_approved_user(user_record: dict[str, str | bool]) -> None:
    approved_users, _ = load_approved_users()
    approved_users[str(user_record["username"]).strip().lower()] = user_record
    save_approved_users(
        sorted(approved_users.values(), key=lambda item: str(item.get("username", "")).lower())
    )


def remove_access_request(staff_id: str) -> None:
    requests, _ = load_access_requests()
    requests.pop(staff_id.strip().lower(), None)
    save_access_requests(sorted(requests.values(), key=lambda item: item["staff_id"].lower()))


def submit_access_request(staff_id: str) -> tuple[bool, str]:
    normalized_staff_id = normalize_staff_id(staff_id)
    if not normalized_staff_id:
        return False, "Please enter a staff ID."

    approved_users, approved_error = load_approved_users()
    if approved_error:
        return False, approved_error
    if normalized_staff_id.lower() in approved_users:
        return False, "This staff ID is already approved. Please sign in with your password."

    requests, request_error = load_access_requests()
    if request_error:
        return False, request_error
    if normalized_staff_id.lower() in requests:
        return False, "This staff ID already has a pending access request."

    requests[normalized_staff_id.lower()] = {
        "staff_id": normalized_staff_id,
        "requested_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    save_access_requests(sorted(requests.values(), key=lambda item: item["staff_id"].lower()))
    return True, "Access request submitted. Please wait for admin approval."


def verify_user_credentials(username: str, password: str) -> dict[str, str | bool] | None:
    approved_users, _ = load_approved_users()
    user = approved_users.get(username.strip().lower())
    if not user or not user.get("active"):
        return None

    salt_hex = str(user.get("salt", "")).strip()
    expected_hash = str(user.get("password_hash", "")).strip()
    if not salt_hex or not expected_hash:
        return None

    _, actual_hash = hash_password_value(password, salt_hex)
    if not hmac.compare_digest(actual_hash, expected_hash):
        return None
    return user


def clear_live_session_state() -> None:
    for key in list(st.session_state.keys()):
        del st.session_state[key]


def schedule_logout() -> None:
    st.session_state["pending_logout"] = True


def complete_login(user: dict[str, str | bool]) -> None:
    session_token = create_auth_session(str(user["username"]))
    st.session_state["auth_user"] = {
        "username": str(user["username"]),
        "display_name": str(user["display_name"]),
        "role": str(user["role"]),
    }
    st.session_state["auth_session_token"] = session_token
    persist_auth_cookie_and_reload(session_token)
    st.stop()


def render_initial_admin_setup() -> None:
    render_auth_screen_background()
    auth_logo_uri = get_cnb_logo_data_uri()
    auth_visual_style = get_auth_visual_background_style()
    logo_html = (
        f'<div class="cnb-auth-brand__logo"><img src="{auth_logo_uri}" alt="CNB logo" /></div>'
        if auth_logo_uri
        else ""
    )

    frame_left, frame_center, frame_right = st.columns([0.08, 0.84, 0.08], vertical_alignment="center")
    with frame_center:
        visual_col, form_col = st.columns([1.08, 0.92], gap="large", vertical_alignment="center")
        with visual_col:
            st.markdown(
                f"""
                <section class="cnb-auth-visual" {auth_visual_style}>
                    <div class="cnb-auth-brand">
                        {logo_html}
                        <div>
                            <div class="cnb-auth-brand__eyebrow">Internal Staff Workspace</div>
                            <p class="cnb-auth-brand__title">Smart Complaint Structuring System</p>
                        </div>
                    </div>
                    <div class="cnb-auth-kicker">First-Time Security Setup</div>
                    <h1>Create the first approved admin</h1>
                    <p>
                        This workspace is protected by approved-user access. Set the first admin staff ID here,
                        then use that account to approve future staff requests and manage sign-in access.
                    </p>
                    <ul class="cnb-auth-list">
                        <li data-step="01"><div><strong>One controlled admin</strong><span>Create the first approved user before anyone can enter the tool.</span></div></li>
                        <li data-step="02"><div><strong>No open registration</strong><span>Future staff request access with Staff ID only and wait for your approval.</span></div></li>
                        <li data-step="03"><div><strong>Temporary operations use</strong><span>Designed for internal complaint generation without permanent complaint storage.</span></div></li>
                    </ul>
                </section>
                """,
                unsafe_allow_html=True,
            )

        with form_col:
            st.markdown(
                """
                <section class="cnb-auth-panel-head">
                    <div class="cnb-auth-panel-head__eyebrow">Access Setup</div>
                    <h2>Create Admin Access</h2>
                    <p>Create the first approved admin staff ID for this internal tool. Open self-registration is not enabled.</p>
                </section>
                """,
                unsafe_allow_html=True,
            )
            st.warning("No approved-user file was found. Create the first admin account to continue.")

            with st.form("initial_admin_setup_form", clear_on_submit=False):
                username = st.text_input("Admin Staff ID")
                display_name = st.text_input("Display Name")
                password = st.text_input("Password", type="password")
                confirm_password = st.text_input("Confirm Password", type="password")
                create_admin = st.form_submit_button("Create Admin User", use_container_width=True, type="primary")

    if not create_admin:
        st.stop()

    username = normalize_staff_id(username)
    display_name = display_name.strip()
    if not username:
        st.error("Please enter an admin staff ID.")
        st.stop()
    if len(password) < 8:
        st.error("Please use a password with at least 8 characters.")
        st.stop()
    if password != confirm_password:
        st.error("Password and confirmation do not match.")
        st.stop()

    admin_record = build_user_record(username=username, password=password, display_name=display_name or username)
    save_approved_users([admin_record])
    complete_login(admin_record)


def render_login_gate() -> dict[str, str | bool]:
    auth_user = st.session_state.get("auth_user")
    if auth_user:
        return auth_user

    restored_user = restore_auth_user_from_cookie()
    if restored_user:
        return restored_user

    approved_users, auth_error = load_approved_users()
    if auth_error:
        st.error(auth_error)
        st.stop()

    if not approved_users:
        render_initial_admin_setup()
        st.stop()

    render_auth_screen_background()
    auth_logo_uri = get_cnb_logo_data_uri()
    auth_visual_style = get_auth_visual_background_style()
    logo_html = (
        f'<div class="cnb-auth-brand__logo"><img src="{auth_logo_uri}" alt="CNB logo" /></div>'
        if auth_logo_uri
        else ""
    )

    sign_in = False
    login_staff_id = ""
    login_password = ""
    request_access = False
    request_staff_id = ""

    frame_left, frame_center, frame_right = st.columns([0.08, 0.84, 0.08], vertical_alignment="center")
    with frame_center:
        visual_col, panel_col = st.columns([1.08, 0.92], gap="large", vertical_alignment="center")
        with visual_col:
            st.markdown(
                f"""
                <section class="cnb-auth-visual" {auth_visual_style}>
                    <div class="cnb-auth-brand">
                        {logo_html}
                        <div>
                            <p class="cnb-auth-brand__title">Smart Complaint Structuring System</p>
                        </div>
                    </div>
                    <ul class="cnb-auth-list">
                        <li data-step="01"><div><strong>Approved staff only</strong><span>Access is limited to users approved by the internal admin of this workspace.</span></div></li>
                        <li data-step="02"><div><strong>Temporary complaint handling</strong><span>Use the tool to generate structured complaint descriptions without permanent complaint storage.</span></div></li>
                        <li data-step="03"><div><strong>Faster internal workflow</strong><span>Generate, copy, review, and reset complaint information in one controlled environment.</span></div></li>
                    </ul>
                </section>
                """,
                unsafe_allow_html=True,
            )

        with panel_col:
            login_tab, request_tab = st.tabs(["Staff Sign In", "Request Access"])
            with login_tab:
                with st.form("approved_user_login_form", clear_on_submit=False):
                    login_staff_id = st.text_input("Staff ID")
                    login_password = st.text_input("Password", type="password")
                    sign_in = st.form_submit_button("Sign In", use_container_width=True, type="primary")

            with request_tab:
                with st.form("staff_access_request_form", clear_on_submit=True):
                    request_staff_id = st.text_input("Staff ID")
                    request_access = st.form_submit_button("Submit Access Request", use_container_width=True, type="primary")

            st.markdown(
                """
                <div class="cnb-auth-note">
                    <strong>Access note:</strong> Requesting access only submits your Staff ID for approval. An approved admin must activate your account and set your password before you can sign in.
                </div>
                """,
                unsafe_allow_html=True,
            )

    if sign_in:
        user = verify_user_credentials(normalize_staff_id(login_staff_id), login_password)
        if not user:
            st.error("Invalid staff ID or password, or your staff ID is not approved yet.")
            st.stop()
        complete_login(user)

    if request_access:
        request_success, request_message = submit_access_request(request_staff_id)
        if request_success:
            st.success(request_message)
        else:
            st.warning(request_message)
        st.stop()

    st.stop()


def _render_auth_status_bar_legacy() -> None:
    auth_user = st.session_state.get("auth_user")
    if not auth_user:
        return

    columns = st.columns([1.35, 0.45], vertical_alignment="center")
    with columns[0]:
        display_name = str(auth_user.get("display_name", auth_user.get("username", "Approved User")))
        role = str(auth_user.get("role", "user")).title()
        st.caption(f"Signed in as `{display_name}` • `{role}`")
    with columns[1]:
        if st.button("Logout", key="auth_logout_button", use_container_width=True):
            schedule_logout()
            st.rerun()


def render_auth_status_bar() -> None:
    auth_user = st.session_state.get("auth_user")
    if not auth_user:
        return

    columns = st.columns([1.35, 0.45], vertical_alignment="center")
    with columns[0]:
        display_name = str(auth_user.get("display_name", auth_user.get("username", "Approved User")))
        role = str(auth_user.get("role", "user")).title()
        st.caption(f"Signed in as `{display_name}` | `{role}`")
    with columns[1]:
        if st.button("Logout", key="auth_logout_button", use_container_width=True):
            schedule_logout()
            st.rerun()


def render_admin_access_panel() -> None:
    auth_user = st.session_state.get("auth_user")
    if not auth_user or str(auth_user.get("role", "")).lower() != "admin":
        return

    access_requests, request_error = load_access_requests()
    approved_users, approved_error = load_approved_users()
    pending_count = 0 if request_error else len(access_requests)
    approved_count = 0 if approved_error else len(approved_users)
    active_count = 0 if approved_error else sum(1 for record in approved_users.values() if bool(record.get("active", True)))
    admin_count = (
        0
        if approved_error
        else sum(1 for record in approved_users.values() if str(record.get("role", "user")).lower() == "admin")
    )

    with st.container():
        st.markdown(
            """
            <section class="cnb-admin-head">
                <div class="cnb-admin-head__eyebrow">Admin Access Management</div>
            </section>
            """,
            unsafe_allow_html=True,
        )

        metric_columns = st.columns(4)
        with metric_columns[0]:
            st.metric("Pending Requests", pending_count)
        with metric_columns[1]:
            st.metric("Approved Users", approved_count)
        with metric_columns[2]:
            st.metric("Active Users", active_count)
        with metric_columns[3]:
            st.metric("Admin Users", admin_count)

        request_tab, approved_tab = st.tabs(["Pending Requests", "Approved Users"])

        with request_tab:
            st.markdown(
                """
                <div class="cnb-admin-card">
                    <div class="cnb-admin-card__eyebrow">Request Review</div>
                    <p class="cnb-admin-card__title">Approve new staff access</p>
                    <p class="cnb-admin-card__text">Select a pending Staff ID, assign the correct role, and set the first password before activation.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
            if request_error:
                st.error(request_error)
            elif not access_requests:
                st.info("No pending access requests.")
            else:
                request_options = sorted(
                    [record["staff_id"] for record in access_requests.values()],
                    key=str.lower,
                )
                selected_request = st.selectbox(
                    "Pending Staff ID",
                    options=[""] + request_options,
                    index=0,
                    format_func=lambda value: "Select..." if value == "" else value,
                    key="admin_pending_request_select",
                )
                if selected_request:
                    request_record = access_requests[selected_request.lower()]
                    requested_at = str(request_record.get("requested_at", "Unknown"))
                    st.markdown(
                        f"""
                        <div class="cnb-admin-meta">
                            <span class="cnb-admin-badge cnb-admin-badge--red">Pending approval</span>
                            <span class="cnb-admin-badge">Staff ID: {selected_request}</span>
                            <span class="cnb-admin-badge cnb-admin-badge--gold">Requested: {requested_at}</span>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

                    with st.form("admin_approve_request_form", clear_on_submit=True):
                        top_left, top_right = st.columns(2)
                        with top_left:
                            display_name = st.text_input("Display Name", value=selected_request)
                        with top_right:
                            role = st.selectbox("Role", options=["user", "admin"], index=0)

                        password_col, confirm_col = st.columns(2)
                        with password_col:
                            password = st.text_input("Password", type="password")
                        with confirm_col:
                            confirm_password = st.text_input("Confirm Password", type="password")

                        action_left, action_right = st.columns(2)
                        with action_left:
                            approve_request = st.form_submit_button(
                                "Approve and Set Password",
                                use_container_width=True,
                                type="primary",
                            )
                        with action_right:
                            remove_request = st.form_submit_button(
                                "Remove Request",
                                use_container_width=True,
                            )

                    if approve_request:
                        if len(password) < 8:
                            st.error("Please use a password with at least 8 characters.")
                        elif password != confirm_password:
                            st.error("Password and confirmation do not match.")
                        else:
                            upsert_approved_user(
                                build_user_record(
                                    username=selected_request,
                                    password=password,
                                    display_name=display_name or selected_request,
                                    role=role,
                                )
                            )
                            remove_access_request(selected_request)
                            st.success(f"Approved {selected_request}.")
                            st.rerun()

                    if remove_request:
                        remove_access_request(selected_request)
                        st.success(f"Removed pending request for {selected_request}.")
                        st.rerun()

        with approved_tab:
            st.markdown(
                """
                <div class="cnb-admin-card">
                    <div class="cnb-admin-card__eyebrow">User Maintenance</div>
                    <p class="cnb-admin-card__title">Manage approved staff accounts</p>
                    <p class="cnb-admin-card__text">Review current users, update display details, control activation status, and reset passwords when needed.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
            if approved_error:
                st.error(approved_error)
            else:
                approved_options = sorted(
                    [record["username"] for record in approved_users.values()],
                    key=str.lower,
                )
                if not approved_options:
                    st.info("No approved users found.")
                else:
                    selected_user = st.selectbox(
                        "Approved Staff ID",
                        options=[""] + approved_options,
                        index=0,
                        format_func=lambda value: "Select..." if value == "" else value,
                        key="admin_approved_user_select",
                    )
                    if selected_user:
                        user_record = approved_users[selected_user.lower()]
                        current_role = str(user_record.get("role", "user")).lower()
                        active = bool(user_record.get("active", True))
                        role_index = 1 if current_role == "admin" else 0
                        status_badge_class = "cnb-admin-badge" if active else "cnb-admin-badge cnb-admin-badge--red"
                        status_label = "Active" if active else "Inactive"
                        st.markdown(
                            f"""
                            <div class="cnb-admin-meta">
                                <span class="{status_badge_class}">{status_label}</span>
                                <span class="cnb-admin-badge">Role: {current_role.title()}</span>
                                <span class="cnb-admin-badge cnb-admin-badge--gold">Display: {str(user_record.get("display_name", selected_user))}</span>
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )

                        with st.form("admin_manage_user_form", clear_on_submit=False):
                            top_left, top_right = st.columns(2)
                            with top_left:
                                display_name = st.text_input(
                                    "Display Name",
                                    value=str(user_record.get("display_name", selected_user)),
                                )
                            with top_right:
                                role = st.selectbox("Role", options=["user", "admin"], index=role_index)

                            active = st.checkbox("Active", value=active)

                            password_col, confirm_col = st.columns(2)
                            with password_col:
                                new_password = st.text_input("New Password", type="password")
                            with confirm_col:
                                confirm_new_password = st.text_input("Confirm New Password", type="password")

                            save_user = st.form_submit_button(
                                "Save User Changes",
                                use_container_width=True,
                                type="primary",
                            )

                        if save_user:
                            if new_password or confirm_new_password:
                                if len(new_password) < 8:
                                    st.error("Please use a password with at least 8 characters.")
                                    st.stop()
                                if new_password != confirm_new_password:
                                    st.error("New password and confirmation do not match.")
                                    st.stop()
                                salt_hex, password_hash = hash_password_value(new_password)
                            else:
                                salt_hex = str(user_record.get("salt", ""))
                                password_hash = str(user_record.get("password_hash", ""))

                            if selected_user.lower() == str(auth_user.get("username", "")).lower() and not active:
                                st.error("You cannot deactivate your own current admin session.")
                                st.stop()

                            updated_record = {
                                "username": selected_user,
                                "display_name": display_name.strip() or selected_user,
                                "role": role,
                                "active": active,
                                "salt": salt_hex,
                                "password_hash": password_hash,
                            }
                            upsert_approved_user(updated_record)

                            if selected_user.lower() == str(auth_user.get("username", "")).lower():
                                st.session_state["auth_user"] = {
                                    "username": updated_record["username"],
                                    "display_name": updated_record["display_name"],
                                    "role": updated_record["role"],
                                }
                            st.success(f"Updated user {selected_user}.")
                            st.rerun()


def apply_canadia_theme() -> None:
    font_face_css = build_local_font_face_css()
    theme_css = dedent(
        """
        <style>
        __FONT_FACE_CSS__

            :root {
                --cnb-red: #d61229;
                --cnb-red-deep: #b31313;
                --cnb-gold: #c7922b;
                --cnb-ink: #1e2749;
                --cnb-muted: #475467;
                --cnb-cream: #fbfaf8;
                --cnb-shell: #f5efe8;
                --cnb-white: #ffffff;
                --cnb-border: rgba(199, 146, 43, 0.28);
                --cnb-shadow: 0 18px 36px rgba(30, 39, 73, 0.08);
            }

            .stApp {
                background:
                    radial-gradient(circle at top right, rgba(214, 18, 41, 0.10), transparent 24%),
                    radial-gradient(circle at top left, rgba(199, 146, 43, 0.10), transparent 18%),
                    linear-gradient(180deg, #fbfaf8 0%, #ffffff 42%, #fbfaf8 100%);
                color: var(--cnb-ink);
                font-family: "PlusJakarta Text", "Segoe UI", sans-serif;
            }

            .block-container {
                max-width: 1280px;
                padding-top: 1.6rem;
                padding-bottom: 3rem;
            }

            .stApp [data-testid="stHeader"] {
                background: rgba(251, 250, 248, 0.78);
                backdrop-filter: blur(12px);
            }

            [data-testid="stHeaderActionElements"],
            [data-testid="stHeadingWithActionElements"] a[href^="#"],
            .stApp a[href^="#"]:has(span.material-symbols-rounded),
            .stApp a[href^="#"]:has(span.material-symbols-outlined) {
                display: none !important;
                visibility: hidden !important;
            }

            h1, h2, h3, h4, h5, h6 {
                font-family: "Avenir", "Segoe UI", sans-serif !important;
                color: var(--cnb-ink);
                letter-spacing: -0.02em;
            }

            .stApp,
            .stApp label,
            .stApp input,
            .stApp textarea,
            .stApp button,
            .stApp li,
            .stApp div[data-baseweb="select"],
            .stApp div[data-baseweb="input"],
            .stApp table,
            .stApp [data-testid="stMarkdownContainer"] li,
            .stApp [data-testid="stMarkdownContainer"] a {
                font-family: "PlusJakarta Text", "Segoe UI", sans-serif !important;
            }

            .stApp p,
            .stApp .cnb-hero h1,
            .stApp .cnb-section h2,
            .stApp .cnb-field-group__title,
            .stApp [data-testid="stSidebar"] h1,
            .stApp [data-testid="stSidebar"] h2,
            .stApp [data-testid="stSidebar"] h3,
            .stApp [data-testid="stMetricLabel"],
            .stApp [data-testid="stMetricValue"] {
                font-family: "Avenir", "Segoe UI", sans-serif !important;
            }

            .material-symbols-rounded,
            .material-symbols-outlined,
            .material-icons,
            .material-icons-round,
            .material-icons-outlined,
            [data-testid="stIconMaterial"] span {
                font-family: "Material Symbols Rounded", "Material Symbols Outlined", "Material Icons" !important;
                font-weight: normal !important;
                font-style: normal !important;
                letter-spacing: normal !important;
                text-transform: none !important;
                white-space: nowrap !important;
            }

            [data-testid="stSidebar"],
            [data-testid="stSidebarCollapsedControl"] {
                display: none !important;
            }

            .cnb-sidebar-shell {
                display: grid;
                gap: 0.95rem;
                padding: 0.15rem 0 0.5rem;
            }

            .cnb-sidebar-card {
                border-radius: 24px;
                background: rgba(255, 255, 255, 0.96);
                border: 1px solid rgba(30,39,73,0.10);
                box-shadow: 0 18px 34px rgba(7, 12, 35, 0.15);
                padding: 1rem;
            }

            .cnb-sidebar-card,
            .cnb-sidebar-card * {
                color: var(--cnb-ink) !important;
            }

            .cnb-sidebar-summary {
                position: relative;
                overflow: hidden;
                background:
                    radial-gradient(circle at top right, rgba(214,18,41,0.10), transparent 34%),
                    linear-gradient(180deg, rgba(255,255,255,0.98) 0%, rgba(251,250,248,0.98) 100%);
            }

            .cnb-sidebar-summary::after {
                content: "";
                position: absolute;
                inset: auto -38px -44px auto;
                width: 120px;
                height: 120px;
                border-radius: 999px;
                background: radial-gradient(circle, rgba(199,146,43,0.16) 0%, rgba(199,146,43,0) 72%);
                pointer-events: none;
            }

            .cnb-sidebar-summary__top {
                display: flex;
                align-items: center;
                gap: 0.85rem;
                margin-bottom: 0.9rem;
            }

            .cnb-sidebar-brand {
                flex: 0 0 58px;
                width: 58px;
                aspect-ratio: 1 / 1;
                padding: 0.2rem;
                border-radius: 999px;
                background: #ffffff;
                border: 1px solid rgba(30,39,73,0.10);
                box-shadow: 0 10px 22px rgba(30,39,73,0.12);
            }

            .cnb-sidebar-brand img {
                display: block;
                width: 100%;
                height: 100%;
                object-fit: cover;
                border-radius: 999px;
            }

            .cnb-sidebar-summary__eyebrow {
                display: inline-block;
                margin-bottom: 0.2rem;
                font-size: 0.69rem;
                font-weight: 800;
                letter-spacing: 0.14em;
                text-transform: uppercase;
                color: var(--cnb-red) !important;
            }

            .cnb-sidebar-summary__title {
                margin: 0;
                font-family: "Avenir", "Segoe UI", sans-serif !important;
                font-size: 1.18rem;
                font-weight: 900;
                line-height: 1.1;
            }

            .cnb-sidebar-summary__text {
                margin: 0;
                color: var(--cnb-muted) !important;
                font-size: 0.92rem;
                line-height: 1.45;
            }

            .cnb-sidebar-tags {
                display: flex;
                flex-wrap: wrap;
                gap: 0.45rem;
                margin-top: 0.9rem;
            }

            .cnb-sidebar-tag {
                display: inline-flex;
                align-items: center;
                padding: 0.35rem 0.72rem;
                border-radius: 999px;
                background: rgba(214,18,41,0.08);
                border: 1px solid rgba(214,18,41,0.10);
                font-size: 0.77rem;
                font-weight: 700;
                white-space: nowrap;
            }

            .cnb-sidebar-card__title {
                margin: 0 0 0.8rem;
                font-family: "Avenir", "Segoe UI", sans-serif !important;
                font-size: 1.03rem;
                font-weight: 900;
            }

            .cnb-sidebar-steps {
                display: grid;
                gap: 0.7rem;
            }

            .cnb-sidebar-step {
                display: grid;
                grid-template-columns: 34px 1fr;
                gap: 0.75rem;
                align-items: start;
                padding: 0.72rem 0.78rem;
                border-radius: 18px;
                background: linear-gradient(180deg, rgba(248,250,255,0.95) 0%, rgba(255,255,255,0.98) 100%);
                border: 1px solid rgba(30,39,73,0.08);
            }

            .cnb-sidebar-step__index {
                display: inline-flex;
                align-items: center;
                justify-content: center;
                width: 34px;
                height: 34px;
                border-radius: 999px;
                background: linear-gradient(135deg, var(--cnb-red) 0%, var(--cnb-red-deep) 100%);
                color: #ffffff !important;
                font-size: 0.78rem;
                font-weight: 800;
                box-shadow: 0 10px 20px rgba(214,18,41,0.18);
            }

            .cnb-sidebar-step__title {
                margin: 0 0 0.18rem;
                font-size: 0.92rem;
                font-weight: 800;
                line-height: 1.3;
            }

            .cnb-sidebar-step__text {
                margin: 0;
                color: var(--cnb-muted) !important;
                font-size: 0.84rem;
                line-height: 1.42;
            }

            .cnb-sidebar-tip {
                background: linear-gradient(180deg, rgba(30,39,73,0.96) 0%, rgba(46,56,96,0.96) 100%);
                border: 1px solid rgba(255,255,255,0.08);
            }

            .cnb-sidebar-tip,
            .cnb-sidebar-tip * {
                color: #ffffff !important;
            }

            .cnb-sidebar-tip__title {
                margin: 0 0 0.6rem;
                font-family: "Avenir", "Segoe UI", sans-serif !important;
                font-size: 0.96rem;
                font-weight: 900;
            }

            .cnb-sidebar-tip__list {
                margin: 0;
                padding-left: 1.05rem;
            }

            .cnb-sidebar-tip__list li {
                margin-bottom: 0.45rem;
                font-size: 0.82rem;
                line-height: 1.42;
                color: rgba(255,255,255,0.86) !important;
            }

            .cnb-hero {
                position: relative;
                overflow: hidden;
                background:
                    radial-gradient(circle at top right, rgba(255,255,255,0.16), transparent 24%),
                    radial-gradient(circle at bottom left, rgba(199,146,43,0.20), transparent 28%),
                    linear-gradient(135deg, #d61229 0%, #b31313 100%);
                border: 1px solid rgba(199,146,43,0.30);
                border-radius: 30px;
                padding: 2rem 2rem 1.7rem;
                margin-bottom: 1.5rem;
                box-shadow: 0 22px 44px rgba(179,19,19,0.24);
            }

            .cnb-hero__top {
                display: flex;
                align-items: center;
                gap: 0.9rem;
                margin-bottom: 0.8rem;
            }

            .cnb-hero__logo {
                flex: 0 0 54px;
                width: 54px;
                height: 54px;
                padding: 0.22rem;
                border-radius: 16px;
                background: rgba(255,255,255,0.96);
                border: 1px solid rgba(255,255,255,0.24);
                box-shadow: 0 14px 30px rgba(30,39,73,0.18);
            }

            .cnb-hero__logo img {
                display: block;
                width: 100%;
                height: 100%;
                object-fit: cover;
                border-radius: 12px;
            }

            .cnb-hero::after {
                content: "";
                position: absolute;
                inset: 0 0 auto auto;
                width: 180px;
                height: 180px;
                background: radial-gradient(circle, rgba(214,18,41,0.18) 0%, rgba(214,18,41,0) 70%);
                pointer-events: none;
            }

            .cnb-hero__eyebrow {
                display: inline-flex;
                align-items: center;
                gap: 0.45rem;
                color: #ffe1a3;
                text-transform: uppercase;
                letter-spacing: 0.16em;
                font-size: 0.76rem;
                font-weight: 700;
            }

            .cnb-hero h1 {
                margin: 0.5rem 0 0.25rem;
                font-size: clamp(2.35rem, 3vw, 3.35rem);
                line-height: 0.95;
                color: #ffffff;
            }

            .cnb-hero p {
                margin: 0.75rem 0 1rem;
                max-width: 760px;
                color: var(--cnb-muted);
                font-size: 1.02rem;
                line-height: 1.55;
            }

            .cnb-hero__chips {
                display: flex;
                flex-wrap: wrap;
                gap: 0.6rem;
            }

            .cnb-chip {
                background: rgba(255,255,255,0.92);
                border: 1px solid rgba(255,255,255,0.20);
                color: var(--cnb-ink);
                border-radius: 999px;
                padding: 0.38rem 0.78rem;
                font-size: 0.9rem;
                font-weight: 600;
            }

            .cnb-auth-visual {
                position: relative;
                overflow: hidden;
                min-height: 28rem;
                border-radius: 32px;
                padding: 1.85rem 1.85rem 1.7rem;
                background:
                    linear-gradient(165deg, rgba(18, 29, 63, 0.84) 0%, rgba(39, 31, 71, 0.78) 46%, rgba(196, 20, 35, 0.58) 100%);
                border: 1px solid rgba(255,255,255,0.12);
                box-shadow: 0 28px 54px rgba(10, 16, 35, 0.26);
                backdrop-filter: blur(7px);
            }

            .cnb-auth-visual::after {
                content: "";
                position: absolute;
                inset: auto -54px -62px auto;
                width: 190px;
                height: 190px;
                border-radius: 999px;
                background: radial-gradient(circle, rgba(255,255,255,0.18) 0%, rgba(255,255,255,0) 72%);
                pointer-events: none;
            }

            .cnb-auth-brand {
                display: flex;
                align-items: center;
                gap: 1rem;
                margin-bottom: 1.35rem;
            }

            .cnb-auth-brand__logo {
                flex: 0 0 68px;
                width: 68px;
                height: 68px;
                padding: 0.28rem;
                border-radius: 22px;
                background: rgba(255,255,255,0.96);
                border: 1px solid rgba(255,255,255,0.18);
                box-shadow: 0 18px 32px rgba(8, 12, 31, 0.22);
            }

            .cnb-auth-brand__logo img {
                display: block;
                width: 100%;
                height: 100%;
                object-fit: cover;
                border-radius: 18px;
            }

            .cnb-auth-brand__eyebrow {
                display: inline-block;
                margin-bottom: 0.25rem;
                color: #ffd999;
                text-transform: uppercase;
                letter-spacing: 0.18em;
                font-size: 0.72rem;
                font-weight: 800;
            }

            .cnb-auth-brand__title {
                margin: 0;
                color: #ffffff;
                font-family: "Avenir", "Segoe UI", sans-serif !important;
                font-size: 1.16rem;
                font-weight: 900;
                line-height: 1.1;
            }

            .cnb-auth-kicker {
                display: inline-flex;
                align-items: center;
                gap: 0.45rem;
                margin-bottom: 0.95rem;
                color: rgba(255,255,255,0.82);
                font-size: 0.8rem;
                font-weight: 700;
                letter-spacing: 0.08em;
                text-transform: uppercase;
            }

            .cnb-auth-kicker::before {
                content: "";
                width: 36px;
                height: 1px;
                background: linear-gradient(90deg, rgba(255,217,153,0.95), transparent);
            }

            .cnb-auth-visual h1 {
                margin: 0 0 0.8rem;
                max-width: 12ch;
                color: #ffffff;
                font-size: clamp(2.2rem, 4vw, 3.45rem);
                line-height: 0.95;
            }

            .cnb-auth-visual p {
                margin: 0;
                max-width: 38rem;
                color: rgba(255,255,255,0.84);
                font-size: 1rem;
                line-height: 1.65;
            }

            .cnb-auth-list {
                display: grid;
                gap: 0.78rem;
                margin: 1.45rem 0 0;
                padding: 0;
                list-style: none;
            }

            .cnb-auth-list li {
                display: grid;
                grid-template-columns: 36px 1fr;
                gap: 0.8rem;
                align-items: start;
                padding: 0.9rem 0.95rem;
                border-radius: 22px;
                background: rgba(255,255,255,0.10);
                border: 1px solid rgba(255,255,255,0.10);
                backdrop-filter: blur(8px);
                color: rgba(255,255,255,0.92);
            }

            .cnb-auth-list li::before {
                content: attr(data-step);
                display: inline-flex;
                align-items: center;
                justify-content: center;
                width: 36px;
                height: 36px;
                border-radius: 999px;
                background: rgba(255,255,255,0.18);
                border: 1px solid rgba(255,255,255,0.22);
                color: #ffffff;
                font-size: 0.8rem;
                font-weight: 800;
            }

            .cnb-auth-list strong {
                display: block;
                margin-bottom: 0.18rem;
                color: #ffffff;
                font-weight: 800;
            }

            .cnb-auth-list span {
                display: block;
                color: rgba(255,255,255,0.76);
                font-size: 0.9rem;
                line-height: 1.5;
            }

            .cnb-auth-panel-head {
                position: relative;
                overflow: hidden;
                margin-bottom: 1rem;
                padding: 1.45rem 1.5rem;
                border-radius: 28px;
                background:
                    radial-gradient(circle at top right, rgba(214,18,41,0.08), transparent 24%),
                    linear-gradient(180deg, rgba(255,255,255,0.98) 0%, rgba(251,250,248,0.98) 100%);
                border: 1px solid rgba(199,146,43,0.26);
                box-shadow: 0 18px 34px rgba(30,39,73,0.08);
            }

            .cnb-auth-panel-head__eyebrow {
                display: inline-flex;
                align-items: center;
                gap: 0.45rem;
                margin-bottom: 0.55rem;
                color: var(--cnb-red);
                text-transform: uppercase;
                letter-spacing: 0.14em;
                font-size: 0.72rem;
                font-weight: 800;
            }

            .cnb-auth-panel-head__eyebrow::before {
                content: "";
                width: 26px;
                height: 1px;
                background: linear-gradient(90deg, var(--cnb-gold), transparent);
            }

            .cnb-auth-panel-head h2 {
                margin: 0;
                font-size: 2rem;
                line-height: 1;
            }

            .cnb-auth-panel-head p {
                margin: 0.62rem 0 0;
                color: var(--cnb-muted);
                font-size: 0.98rem;
                line-height: 1.58;
            }

            .cnb-auth-note {
                margin-top: 0.8rem;
                padding: 0.9rem 1rem;
                border-radius: 18px;
                background: rgba(255,255,255,0.82);
                border: 1px solid rgba(255,255,255,0.34);
                box-shadow: 0 16px 30px rgba(10, 16, 35, 0.12);
                backdrop-filter: blur(12px);
                color: var(--cnb-muted);
                font-size: 0.92rem;
                line-height: 1.48;
            }

            .cnb-auth-note strong {
                color: var(--cnb-ink);
            }

            .cnb-admin-head {
                position: relative;
                overflow: hidden;
                margin-bottom: 1rem;
                padding: 1.2rem 1.35rem;
                border-radius: 24px;
                background:
                    radial-gradient(circle at top right, rgba(255,255,255,0.12), transparent 26%),
                    linear-gradient(135deg, var(--cnb-red) 0%, var(--cnb-red-deep) 100%);
                border: 1px solid rgba(255,255,255,0.16);
                box-shadow: 0 18px 34px rgba(179,19,19,0.22);
            }

            .cnb-admin-head__eyebrow {
                display: inline-flex;
                align-items: center;
                gap: 0.45rem;
                margin-bottom: 0.5rem;
                color: #ffffff;
                text-transform: uppercase;
                letter-spacing: 0.14em;
                font-size: 1rem;
                font-weight: 800;
            }

            .cnb-admin-head h3 {
                margin: 0;
                font-size: 1.45rem;
                line-height: 1.05;
            }

            .cnb-admin-head p {
                margin: 0.5rem 0 0;
                color: var(--cnb-muted);
                font-size: 0.94rem;
                line-height: 1.55;
            }

            .cnb-admin-card {
                margin-bottom: 0.9rem;
                padding: 1rem 1.05rem;
                border-radius: 22px;
                background: rgba(255,255,255,0.88);
                border: 1px solid rgba(30,39,73,0.08);
                box-shadow: 0 12px 28px rgba(30,39,73,0.06);
            }

            .cnb-admin-card__eyebrow {
                display: inline-block;
                margin-bottom: 0.28rem;
                color: var(--cnb-red);
                text-transform: uppercase;
                letter-spacing: 0.14em;
                font-size: 0.68rem;
                font-weight: 800;
            }

            .cnb-admin-card__title {
                margin: 0;
                font-family: "Avenir", "Segoe UI", sans-serif !important;
                font-size: 1.08rem;
                font-weight: 900;
                color: var(--cnb-ink);
            }

            .cnb-admin-card__text {
                margin: 0.35rem 0 0;
                color: var(--cnb-muted);
                font-size: 0.9rem;
                line-height: 1.5;
            }

            .cnb-admin-meta {
                display: flex;
                flex-wrap: wrap;
                gap: 0.55rem;
                margin: 0.3rem 0 0.95rem;
            }

            .cnb-admin-badge {
                display: inline-flex;
                align-items: center;
                padding: 0.35rem 0.7rem;
                border-radius: 999px;
                background: rgba(30,39,73,0.06);
                border: 1px solid rgba(30,39,73,0.08);
                color: var(--cnb-ink);
                font-size: 0.8rem;
                font-weight: 700;
            }

            .cnb-admin-badge--red {
                background: rgba(214,18,41,0.08);
                border-color: rgba(214,18,41,0.14);
                color: var(--cnb-red);
            }

            .cnb-admin-badge--gold {
                background: rgba(199,146,43,0.10);
                border-color: rgba(199,146,43,0.16);
                color: #8d6115;
            }

            .cnb-section {
                margin: 1.35rem 0 0.9rem;
                padding: 1.25rem 1.45rem;
                border-left: 4px solid var(--cnb-red);
                border-right: 4px solid var(--cnb-red);
                border-radius: 22px;
                background:
                    radial-gradient(circle at top right, rgba(214,18,41,0.05), transparent 26%),
                    linear-gradient(135deg, rgba(255,255,255,0.96) 0%, rgba(251,250,248,0.98) 100%);
                border-top: 1px solid rgba(199,146,43,0.22);
                border-bottom: 1px solid rgba(30,39,73,0.06);
                box-shadow: 0 16px 34px rgba(30,39,73,0.08);
            }

            .cnb-section h2 {
                margin: 0;
                font-size: 2rem;
            }

            .cnb-section p {
                margin: 0.55rem 0 0;
                color: var(--cnb-muted);
                line-height: 1.45;
            }

            [data-testid="stForm"] {
                background: rgba(255,255,255,0.84);
                border: 1px solid var(--cnb-border);
                border-radius: 26px;
                padding: 1.2rem 1.2rem 0.7rem;
                box-shadow: var(--cnb-shadow);
            }

            .cnb-field-group {
                background: rgba(255,255,255,0.78);
                border: 1px solid rgba(30,39,73,0.08);
                border-radius: 22px;
                box-shadow: 0 12px 28px rgba(30,39,73,0.05);
                padding: 1rem 1rem 0.35rem;
                margin-bottom: 0.9rem;
            }

            .cnb-field-group__title {
                display: flex;
                align-items: center;
                gap: 0.6rem;
                margin-bottom: 0.9rem;
                color: var(--cnb-ink);
                font-weight: 700;
                font-size: 1.02rem;
            }

            .cnb-field-group__title::before {
                content: "";
                width: 10px;
                height: 10px;
                border-radius: 999px;
                background: linear-gradient(135deg, var(--cnb-red), var(--cnb-gold));
                box-shadow: 0 0 0 4px rgba(214,18,41,0.08);
            }

            .cnb-issue-selector {
                background: rgba(255,255,255,0.84);
                border: 1px solid var(--cnb-border);
                border-radius: 26px;
                padding: 1.1rem 1.1rem 0.9rem;
                box-shadow: var(--cnb-shadow);
                margin-bottom: 1rem;
            }

            .cnb-issue-selector__title {
                display: inline-block;
                padding: 0.55rem 1rem;
                border-radius: 14px;
                background: linear-gradient(135deg, var(--cnb-red) 0%, var(--cnb-red-deep) 100%);
                color: #ffffff !important;
                font-family: "Avenir", "Segoe UI", sans-serif !important;
                font-weight: 900;
                margin-bottom: 0.9rem;
            }

            .cnb-issue-grid {
                display: grid;
                grid-template-columns: repeat(5, minmax(0, 1fr));
                gap: 1rem 1.1rem;
                margin-bottom: 0.6rem;
            }

            .cnb-issue-link {
                display: flex;
                align-items: center;
                justify-content: center;
                min-height: 58px;
                border-radius: 999px;
                background: linear-gradient(135deg, var(--cnb-red) 0%, var(--cnb-red-deep) 100%);
                color: #ffffff !important;
                text-decoration: none !important;
                font-family: "Avenir", "Segoe UI", sans-serif !important;
                font-size: 0.98rem;
                font-weight: 700;
                box-shadow: 0 14px 30px rgba(214,18,41,0.24);
                transition: transform 0.18s ease, box-shadow 0.18s ease, background 0.18s ease, color 0.18s ease;
                padding: 0.75rem 1rem;
                text-align: center;
            }

            .cnb-issue-link:hover {
                transform: translateY(-1px);
                box-shadow: 0 18px 34px rgba(214,18,41,0.28);
                color: #ffffff !important;
            }

            .cnb-issue-link--active,
            .cnb-issue-link--active:hover,
            .cnb-issue-link--active:visited {
                background: #ffffff !important;
                color: var(--cnb-red) !important;
                border: 1px solid rgba(214,18,41,0.18);
                box-shadow: 0 16px 32px rgba(30,39,73,0.12);
            }

            @media (max-width: 1100px) {
                .cnb-issue-grid {
                    grid-template-columns: repeat(3, minmax(0, 1fr));
                }
            }

            @media (max-width: 760px) {
                .cnb-issue-grid {
                    grid-template-columns: repeat(2, minmax(0, 1fr));
                }
            }

            .cnb-issue-active {
                margin: 0.9rem 0 0.15rem;
                color: var(--cnb-red);
                font-weight: 700;
            }

            .stTextInput input,
            .stTextArea textarea,
            .stDateInput input,
            [data-baseweb="select"] > div,
            [data-baseweb="input"] > div {
                background: rgba(255,255,255,0.96) !important;
                border: 1px solid rgba(30,39,73,0.14) !important;
                border-radius: 16px !important;
                box-shadow: 0 10px 24px rgba(30,39,73,0.06);
            }

            .stTextInput input:focus,
            .stTextArea textarea:focus {
                border-color: rgba(214,18,41,0.44) !important;
                box-shadow: 0 0 0 1px rgba(214,18,41,0.18);
            }

            [data-testid="stFileUploader"] {
                background: rgba(255,255,255,0.78);
                border: 1.5px dashed rgba(199,146,43,0.55);
                border-radius: 22px;
                padding: 0.35rem;
                box-shadow: var(--cnb-shadow);
            }

            [data-testid="stFileUploader"] section {
                background: transparent;
            }

            .stButton > button,
            .stDownloadButton > button {
                border: none !important;
                border-radius: 999px !important;
                font-weight: 700 !important;
                padding: 0.72rem 1.18rem !important;
                transition: transform 0.18s ease, box-shadow 0.18s ease, filter 0.18s ease;
            }

            .stButton > button[kind="primary"],
            .stDownloadButton > button {
                background: linear-gradient(135deg, var(--cnb-red) 0%, var(--cnb-red-deep) 100%) !important;
                color: #ffffff !important;
                box-shadow: 0 14px 30px rgba(214,18,41,0.24);
            }

            .stButton > button[kind="primary"]:hover,
            .stDownloadButton > button:hover {
                transform: translateY(-1px);
                box-shadow: 0 18px 34px rgba(214,18,41,0.28);
                filter: saturate(1.04);
            }

            .stButton > button[kind="secondary"] {
                background: #ffffff !important;
                color: var(--cnb-red) !important;
                border: 1px solid rgba(214,18,41,0.18) !important;
                box-shadow: 0 16px 32px rgba(30,39,73,0.12);
            }

            .stButton > button[kind="secondary"]:hover {
                transform: translateY(-1px);
                background: #ffffff !important;
                color: var(--cnb-red) !important;
                box-shadow: 0 18px 34px rgba(30,39,73,0.16);
                filter: none;
            }

            [data-testid="stMetric"] {
                background: rgba(255,255,255,0.88);
                border: 1px solid var(--cnb-border);
                border-top: 4px solid var(--cnb-gold);
                border-radius: 20px;
                padding: 1rem 1.05rem;
                box-shadow: var(--cnb-shadow);
            }

            [data-testid="stMetricLabel"],
            [data-testid="stMetricValue"] {
                color: var(--cnb-ink);
            }

            [data-testid="stDataFrame"] {
                border: 1px solid rgba(30,39,73,0.10);
                border-radius: 22px;
                overflow: hidden;
                box-shadow: var(--cnb-shadow);
                background: rgba(255,255,255,0.92);
            }

            [data-testid="stTable"] {
                border-radius: 20px;
                overflow: hidden;
            }

            .stAlert {
                border-radius: 18px;
                border: 1px solid rgba(30,39,73,0.08);
            }

            .stTabs [data-baseweb="tab-list"] {
                gap: 0.45rem;
            }

            .stTabs [data-baseweb="tab"] {
                border-radius: 999px;
                background: rgba(255,255,255,0.7);
                border: 1px solid rgba(30,39,73,0.08);
                padding: 0.5rem 0.95rem;
            }

            .stTabs [aria-selected="true"] {
                background: rgba(214,18,41,0.10);
                color: var(--cnb-red);
                border-color: rgba(214,18,41,0.2);
            }
        </style>
        """
    ).replace("__FONT_FACE_CSS__", font_face_css)
    st.markdown(theme_css, unsafe_allow_html=True)


def render_hero() -> None:
    st.markdown(
        f"""
        <section class="cnb-hero">
            <div class="cnb-hero__top">
                <div class="cnb-hero__eyebrow">Canadia-Inspired Interface</div>
            </div>
            <h1>Smart Complaint Structuring System</h1>
            <div class="cnb-hero__chips">
                <span class="cnb-chip">Hybrid Complaint Extraction</span>
                <span class="cnb-chip">CSV and Excel Ready</span>
            </div>
        </section>
        """,
        unsafe_allow_html=True,
    )


def render_sidebar_overview() -> None:
    return None


def render_section_header(index: str, title: str, subtitle: str) -> None:
    st.markdown(
        f"""
        <div class="cnb-section">
            <h2>{title}</h2>
            {f"<p>{subtitle}</p>" if subtitle else ""}
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_main_issue_selector(state_key: str) -> str | None:
    st.markdown('<div class="cnb-issue-selector__title">Main Issues</div>', unsafe_allow_html=True)

    selected_issue = st.session_state.get(state_key)
    for issue_row in (MAIN_ISSUE_OPTIONS[:5], MAIN_ISSUE_OPTIONS[5:]):
        columns = st.columns(len(issue_row))
        for column, issue in zip(columns, issue_row):
            with column:
                if st.button(
                    issue,
                    key=f"{state_key}_{issue}",
                    use_container_width=True,
                    type="secondary" if issue == selected_issue else "primary",
                ):
                    if st.session_state.get(state_key) != issue:
                        st.session_state[state_key] = issue
                        st.session_state["single_generated_description"] = ""
                        st.rerun()
                    selected_issue = issue

    if selected_issue:
        st.markdown(
            f'<div class="cnb-issue-active">Selected issue: {selected_issue}</div>',
            unsafe_allow_html=True,
        )
    else:
        st.info("Choose a main issue to load the required input fields.")
    return selected_issue


def keep_account_number_in_widget_state(widget_key: str) -> None:
    raw_value = st.session_state.get(widget_key, "")
    if raw_value is None:
        st.session_state[widget_key] = ""
        return
    st.session_state[widget_key] = "".join(character for character in str(raw_value) if character.isdigit())


def keep_phone_number_in_widget_state(widget_key: str) -> None:
    raw_value = st.session_state.get(widget_key, "")
    if raw_value is None:
        st.session_state[widget_key] = ""
        return
    st.session_state[widget_key] = "".join(character for character in str(raw_value) if character.isdigit())


def keep_amount_in_widget_state(widget_key: str) -> None:
    raw_value = st.session_state.get(widget_key, "")
    if raw_value is None:
        st.session_state[widget_key] = ""
        return
    st.session_state[widget_key] = "".join(
        character for character in str(raw_value) if character.isdigit() or character in {".", ","}
    )


def render_numeric_input_guard() -> None:
    st.html(
        """
        <script>
        (() => {
          const fieldRules = {
            "Transaction Amount": {
              inputMode: "decimal",
              pattern: "[0-9.,]*",
              allowChar: (value) => /^[0-9.,]$/.test(value),
              sanitize: (value) => value.replace(/[^0-9.,]/g, ""),
            },
            "Account Number": {
              inputMode: "numeric",
              pattern: "[0-9]*",
              allowChar: (value) => /^[0-9]$/.test(value),
              sanitize: (value) => value.replace(/\\D/g, ""),
            },
            "Phone Number": {
              inputMode: "numeric",
              pattern: "[0-9]*",
              allowChar: (value) => /^[0-9]$/.test(value),
              sanitize: (value) => value.replace(/\\D/g, ""),
            },
          };
          const valueSetter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value")?.set;

          const setInputValue = (input, nextValue) => {
            if (!valueSetter) {
              input.value = nextValue;
            } else {
              valueSetter.call(input, nextValue);
            }
            input.dispatchEvent(new Event("input", { bubbles: true }));
          };

          const attachInputGuard = (input, fieldName) => {
            const rule = fieldRules[fieldName];
            if (!input || !rule || input.dataset.cnbGuardField === fieldName) {
              return;
            }

            input.dataset.cnbGuardField = fieldName;
            input.setAttribute("inputmode", rule.inputMode);
            input.setAttribute("pattern", rule.pattern);
            input.setAttribute("autocomplete", "off");

            input.addEventListener("beforeinput", (event) => {
              if (
                !event.data ||
                event.inputType?.startsWith("delete") ||
                event.inputType === "insertFromPaste" ||
                event.inputType === "insertFromDrop"
              ) {
                return;
              }
              if (!rule.allowChar(event.data)) {
                event.preventDefault();
              }
            });

            input.addEventListener("keydown", (event) => {
              if (event.ctrlKey || event.metaKey || event.altKey) {
                return;
              }
              const allowedKeys = new Set([
                "Backspace", "Delete", "ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown",
                "Home", "End", "Tab", "Enter",
              ]);
              if (allowedKeys.has(event.key)) {
                return;
              }
              if (!rule.allowChar(event.key)) {
                event.preventDefault();
              }
            });

            input.addEventListener("paste", (event) => {
              const pasted = (event.clipboardData || window.clipboardData)?.getData("text") || "";
              const sanitized = rule.sanitize(pasted);
              if (sanitized !== pasted) {
                event.preventDefault();
                const start = input.selectionStart ?? input.value.length;
                const end = input.selectionEnd ?? input.value.length;
                const nextValue = input.value.slice(0, start) + sanitized + input.value.slice(end);
                setInputValue(input, nextValue);
                const caret = start + sanitized.length;
                input.setSelectionRange(caret, caret);
              }
            });

            input.addEventListener("input", () => {
              const sanitized = rule.sanitize(input.value);
              if (sanitized !== input.value) {
                const caret = input.selectionStart ?? sanitized.length;
                setInputValue(input, sanitized);
                input.setSelectionRange(Math.min(caret, sanitized.length), Math.min(caret, sanitized.length));
              }
            });
          };

          const scanInputs = () => {
            document.querySelectorAll('[data-testid="stTextInput"]').forEach((container) => {
              const label = container.querySelector("label");
              const input = container.querySelector("input");
              const labelText = (label?.textContent || "").replace(/\\s+/g, " ").trim();
              if (fieldRules[labelText]) {
                attachInputGuard(input, labelText);
              }
            });
          };

          scanInputs();
          if (!window.cnbNumericInputObserver) {
            window.cnbNumericInputObserver = new MutationObserver(() => scanInputs());
            window.cnbNumericInputObserver.observe(document.body, { childList: true, subtree: true });
          }
        })();
        </script>
        """,
        unsafe_allow_javascript=True,
    )


def render_issue_remark_field(selected_issue: str | None, prefix: str) -> tuple[str | None, str | None, str]:
    if not selected_issue:
        return None, None, ""

    issue_config = ISSUE_FORM_CONFIGS[selected_issue]
    for index, field_config in enumerate(issue_config["fields"]):
        if field_config["field"] != "Remark":
            continue

        widget_key = f"{prefix}_{selected_issue}_Remark_{index}".replace(" ", "_").replace("/", "_")
        value = st.text_area(field_config["label"], key=widget_key, height=92)
        cleaned_value = str(value).strip()
        store_as = field_config.get("store_as", "Remark")
        serialized_as = field_config.get("serialized_as", store_as)
        return store_as, serialized_as, cleaned_value

    return None, None, ""


def reset_issue_form_state(selected_issue: str | None, prefix: str) -> None:
    if not selected_issue:
        st.session_state["single_generated_description"] = ""
        return

    issue_config = ISSUE_FORM_CONFIGS[selected_issue]
    for index, field_config in enumerate(issue_config["fields"]):
        widget_key = f"{prefix}_{selected_issue}_{field_config['field']}_{index}".replace(" ", "_").replace("/", "_")
        field_name = field_config["field"]
        widget_kind = field_config["kind"]

        if field_name == "Trxn Date":
            st.session_state[widget_key] = None
        elif widget_kind == "select":
            st.session_state[widget_key] = ""
        else:
            st.session_state[widget_key] = ""

    st.session_state["single_generated_description"] = ""
    st.session_state.pop("structured_df", None)
    st.session_state.pop("quality_df", None)
    st.session_state.pop("data_source", None)
    st.session_state.pop("batch_results_signature", None)


def schedule_issue_form_reset(selected_issue: str | None, prefix: str) -> None:
    st.session_state["pending_issue_reset"] = {
        "selected_issue": selected_issue or "",
        "prefix": prefix,
    }


def get_uploaded_file_signature(uploaded_file) -> str | None:
    if uploaded_file is None:
        return None
    return f"{uploaded_file.name}:{getattr(uploaded_file, 'size', '')}:{getattr(uploaded_file, 'type', '')}"


def clear_batch_session_state() -> None:
    st.session_state.pop("structured_df", None)
    st.session_state.pop("quality_df", None)
    st.session_state.pop("data_source", None)
    st.session_state.pop("batch_results_signature", None)


def render_issue_specific_fields(selected_issue: str | None, prefix: str) -> tuple[dict[str, str], dict[str, str]]:
    if not selected_issue:
        return {}, {}

    issue_config = ISSUE_FORM_CONFIGS[selected_issue]
    structured_input: dict[str, str] = {"Category": issue_config["category"]}
    serialized_input: dict[str, str] = {"Category": issue_config["category"]}

    st.markdown(
        f"""
        <div class="cnb-field-group">
            <div class="cnb-field-group__title">{selected_issue} Details</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    columns = st.columns(2)
    render_index = 0
    for index, field_config in enumerate(issue_config["fields"]):
        field_name = field_config["field"]
        if field_name in {"_Receiving Channel", "Remark"}:
            continue
        label = field_config["label"]
        widget_kind = field_config["kind"]
        widget_key = f"{prefix}_{selected_issue}_{field_name}_{index}".replace(" ", "_").replace("/", "_")

        with columns[render_index % 2]:
            if selected_issue == "Card" and field_name == "ATM location":
                selected_device = clean_text(serialized_input.get("Sub Category", ""))
                if selected_device in CARD_ATM_LOCATION_DEVICES:
                    location_options = CARD_DEVICE_LOCATION_OPTIONS[selected_device]
                    value = st.selectbox(
                        label,
                        options=[""] + location_options,
                        index=0,
                        format_func=lambda option: "Select..." if option == "" else option,
                        key=widget_key,
                    )
                else:
                    placeholder = "Select ATM / CRM / VTM / SEM device first"
                    if selected_device in {"POS", "E-Commerce"}:
                        placeholder = "Not applicable for POS or E-Commerce"
                    value = st.selectbox(
                        label,
                        options=[""],
                        index=0,
                        format_func=lambda option: placeholder,
                        key=widget_key,
                        disabled=True,
                    )
            elif widget_kind == "select":
                value = st.selectbox(
                    label,
                    options=[""] + field_config["options"],
                    index=0,
                    format_func=lambda option: "Select..." if option == "" else option,
                    key=widget_key,
                )
            elif field_name == "Trxn Date":
                value = st.date_input(
                    label,
                    value=None,
                    key=widget_key,
                    format="DD/MM/YYYY",
                )
            elif widget_kind == "textarea":
                value = st.text_area(label, key=widget_key, height=110)
            elif field_name == "Transaction Amount":
                value = st.text_input(
                    label,
                    key=widget_key,
                    on_change=keep_amount_in_widget_state,
                    args=(widget_key,),
                    placeholder="Numbers, . and ,",
                )
            elif field_name == "Account number":
                value = st.text_input(
                    label,
                    key=widget_key,
                    on_change=keep_account_number_in_widget_state,
                    args=(widget_key,),
                    placeholder="Numbers only",
                )
            elif field_name == "Phone Number":
                value = st.text_input(
                    label,
                    key=widget_key,
                    on_change=keep_phone_number_in_widget_state,
                    args=(widget_key,),
                    placeholder="Numbers only",
                )
            else:
                value = st.text_input(label, key=widget_key)
        render_index += 1

        if field_name == "Trxn Date" and value is not None:
            cleaned_value = value.strftime("%d/%m/%Y")
        else:
            cleaned_value = str(value).strip()
        if cleaned_value:
            store_as = field_config.get("store_as", field_name)
            serialized_as = field_config.get("serialized_as", store_as)
            if store_as in OUTPUT_COLUMNS:
                structured_input[store_as] = cleaned_value
            if serialized_as in SERIALIZED_DESCRIPTION_FIELDS:
                serialized_input[serialized_as] = cleaned_value

    render_numeric_input_guard()
    return structured_input, serialized_input


def format_serialized_description_value(field: str, value: str, selected_issue: str) -> str:
    if not has_value(value):
        if field == "Hash Ref" and selected_issue == "Bakong":
            return "N/A"
        return ""

    cleaned_value = clean_text(value)
    if field == "Trxn Date":
        normalized_date = normalize_date(cleaned_value)
        if normalized_date:
            return pd.to_datetime(normalized_date).strftime("%d-%b-%y")
    return cleaned_value


def build_generated_description(selected_issue: str | None, serialized_input: dict[str, str]) -> str:
    if not selected_issue:
        return ""

    serialized_record = {field: "" for field in SERIALIZED_DESCRIPTION_FIELDS}
    serialized_record["Category"] = ISSUE_FORM_CONFIGS[selected_issue]["category"]
    serialized_record.update(serialized_input)

    return "|".join(
        format_serialized_description_value(field, serialized_record.get(field, ""), selected_issue)
        for field in SERIALIZED_DESCRIPTION_FIELDS
    )


def copy_text_to_clipboard(text: str) -> bool:
    cleaned = clean_text(text)
    if not cleaned or win32clipboard is None:
        return False

    for _ in range(3):
        try:
            win32clipboard.OpenClipboard()
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText(cleaned, win32clipboard.CF_UNICODETEXT)
            win32clipboard.CloseClipboard()
            return True
        except Exception:
            try:
                win32clipboard.CloseClipboard()
            except Exception:
                pass
            time.sleep(0.1)
    return False


def render_structured_fields(prefix: str) -> dict[str, str]:
    values: dict[str, str] = {}
    for group_name, fields in INPUT_FIELD_GROUPS.items():
        st.markdown(
            f"""
            <div class="cnb-field-group">
                <div class="cnb-field-group__title">{group_name}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        columns = st.columns(2)
        for index, field in enumerate(fields):
            with columns[index % 2]:
                if field in STRUCTURED_DROPDOWN_OPTIONS:
                    selected_value = st.selectbox(
                        field,
                        options=[""] + STRUCTURED_DROPDOWN_OPTIONS[field],
                        index=0,
                        format_func=lambda value: "Select..." if value == "" else value,
                        key=f"{prefix}_{field}",
                    )
                    values[field] = selected_value.strip()
                else:
                    values[field] = st.text_input(field, key=f"{prefix}_{field}")
    return values


def load_uploaded_table(uploaded_file) -> pd.DataFrame:
    file_name = uploaded_file.name.lower()
    if file_name.endswith(".csv"):
        return pd.read_csv(uploaded_file)
    if file_name.endswith(".xlsx"):
        excel_file = pd.ExcelFile(uploaded_file)
        preferred_sheet = "Complaints" if "Complaints" in excel_file.sheet_names else excel_file.sheet_names[0]
        return pd.read_excel(excel_file, sheet_name=preferred_sheet)
    raise ValueError("Unsupported file type. Please upload a CSV or XLSX file.")


def render_quality_summary(structured_df: pd.DataFrame, quality_df: pd.DataFrame) -> None:
    summary = summarize_quality(structured_df)

    render_section_header(
        "04",
        "Validation and Data Quality",
        "Monitor extraction completeness, missing fields, and record-level confidence before export.",
    )
    metric_columns = st.columns(3)
    metric_columns[0].metric("Records", summary["total_records"])
    metric_columns[1].metric("Average Completion", f"{summary['average_completion']}%")
    metric_columns[2].metric("Fully Structured", summary["fully_structured_records"])

    quality_columns = st.columns(2)
    with quality_columns[0]:
        st.markdown("**Top Missing Fields**")
        if summary["top_missing_fields"].empty:
            st.info("No missing fields detected.")
        else:
            st.dataframe(summary["top_missing_fields"], use_container_width=True, hide_index=True)

    with quality_columns[1]:
        st.markdown("**Top Unknown Fields**")
        if summary["top_unknown_fields"].empty:
            st.info("No unknown fields detected.")
        else:
            st.dataframe(summary["top_unknown_fields"], use_container_width=True, hide_index=True)

    st.markdown("**Record-Level Validation**")
    st.dataframe(quality_df, use_container_width=True, hide_index=True)


def render_export_section(structured_df: pd.DataFrame, quality_df: pd.DataFrame) -> None:
    render_section_header(
        "05",
        "Export",
        "Download clean structured data for downstream dashboarding, operations review, or archival use.",
    )
    export_columns = st.columns(2)
    with export_columns[0]:
        st.download_button(
            "Download Structured CSV",
            data=dataframe_to_csv_bytes(structured_df),
            file_name="structured_complaints.csv",
            mime="text/csv",
            use_container_width=True,
        )
    with export_columns[1]:
        st.download_button(
            "Download Structured Excel",
            data=dataframe_to_excel_bytes(structured_df, quality_df),
            file_name="structured_complaints.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


def render_template_downloads() -> None:
    template_df = create_template_dataframe()
    template_bytes = BytesIO()
    with pd.ExcelWriter(template_bytes, engine="openpyxl") as writer:
        template_df.to_excel(writer, sheet_name="template", index=False)
    template_bytes.seek(0)

    columns = st.columns(2)
    with columns[0]:
        st.download_button(
            "Download CSV Template",
            data=dataframe_to_csv_bytes(template_df),
            file_name="complaint_template.csv",
            mime="text/csv",
            use_container_width=True,
        )
    with columns[1]:
        st.download_button(
            "Download Excel Template",
            data=template_bytes.getvalue(),
            file_name="complaint_template.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


def main() -> None:
    apply_canadia_theme()
    extractor = ComplaintExtractor()

    render_hero()

    render_section_header(
        "01",
        "Single Complaint Input",
        "Select a main issue, fill the required details, generate the serialized complaint description, and process it.",
    )
    selected_issue = render_main_issue_selector("single_selected_issue")
    pending_reset = st.session_state.pop("pending_issue_reset", None)
    if pending_reset:
        reset_issue_form_state(
            pending_reset.get("selected_issue") or selected_issue,
            pending_reset.get("prefix", "single_issue"),
        )
    structured_input, serialized_input = render_issue_specific_fields(selected_issue, "single_issue")

    remark_store_as, remark_serialized_as, remark_value = render_issue_remark_field(selected_issue, "single_issue")
    if remark_value:
        if remark_store_as in OUTPUT_COLUMNS:
            structured_input[remark_store_as] = remark_value
        if remark_serialized_as in SERIALIZED_DESCRIPTION_FIELDS:
            serialized_input[remark_serialized_as] = remark_value

    description_header_columns = st.columns([1.35, 0.55, 0.8], vertical_alignment="bottom")
    with description_header_columns[0]:
        st.markdown("**Complaint Description**")
    with description_header_columns[1]:
        reset_form = st.button(
            "Reset",
            key="single_reset_button",
            use_container_width=True,
            type="primary",
        )
    with description_header_columns[2]:
        generate_description = st.button(
            "Generate",
            key="single_generate_button",
            use_container_width=True,
            type="primary",
        )

    if reset_form:
        schedule_issue_form_reset(selected_issue, "single_issue")
        st.rerun()

    if generate_description:
        if not selected_issue:
            st.warning("Please choose a main issue first.")
        else:
            st.session_state["single_generated_description"] = build_generated_description(
                selected_issue,
                serialized_input,
            )

    complaint_text = st.text_area(
        "Complaint Description",
        height=180,
        placeholder="Press Generate to build the serialized complaint description.",
        key="single_generated_description",
        label_visibility="collapsed",
    )

    copy_columns = st.columns([1.35, 0.55, 0.8], vertical_alignment="bottom")
    with copy_columns[2]:
        copy_description = st.button("Copy", key="single_copy_button", use_container_width=True, type="primary")

    if copy_description:
        if copy_text_to_clipboard(complaint_text):
            st.success("Complaint description copied to clipboard.")
        elif win32clipboard is None:
            st.info("Direct clipboard copy is not available in this deployment. Please select and copy the complaint description manually.")
        else:
            st.warning("There is no complaint description to copy yet.")

    render_section_header(
        "02",
        "Batch Upload",
        "",
    )
    st.write("Upload a CSV or XLSX file. The app will auto-detect complaint text and known structured columns.")
    with st.expander("Batch Input Guideline", expanded=False):
        st.markdown(
            """
            Strict format is not required. Users can write raw complaint descriptions naturally or randomly.

            The smart extractor works best when the description still contains the important complaint facts.

            These are only examples of raw descriptions that the system can understand:

            1. Serialized format
            ```text
            M|Bakong|KHQR|Canadia Bank|Acleda Bank Plc.|360|USD|FT26hb0R5C00|N/A|Customer concerned receiver did not receive||||Medium|MBv3||||0410306388048|01-Mar-26||||
            ```

            2. Labeled format
            ```text
            Category: Card Issue | Sub Category: ATM | Card Type: Visa Debit Card | Card Issue Type: Card Capture | Amount: 45.09 | Currency: USD | Txn Ref: FT9393FT | Account Number: 000009900 | Date: 04/02/2026 | ATM Location: 00100102 - CANADIA TOWER 02 (I-ONE) | Remark: Customer concerned card captured by ATM machine | Complaint Level: Low
            ```

            3. Natural sentence format
            ```text
            M Bakong KHQR transfer from ABA Bank to Canadia Bank amount 30.50 USD, txn ref FT9004, hash 903493, account 0014343433433, date 30/03/2026, receiver not yet receive, level Medium.
            ```

            For best results, include these whenever possible:
            - issue/category and sub category
            - sender bank and receiver bank
            - amount and currency
            - transaction reference
            - date
            - account number or phone number when relevant
            - short complaint remark
            - complaint level if known

            Random wording is acceptable as long as the key information is present in the text.
            """
        )

    batch_file = st.file_uploader(
        "Upload complaint file",
        type=["csv", "xlsx"],
        label_visibility="collapsed",
    )
    current_batch_signature = get_uploaded_file_signature(batch_file)
    previous_batch_signature = st.session_state.get("batch_results_signature")
    if previous_batch_signature and current_batch_signature != previous_batch_signature:
        clear_batch_session_state()

    complaint_column_override = st.text_input(
        "Optional complaint text column override",
        help="Use this only if your raw complaint text lives in a custom column name the app cannot detect.",
    )

    if st.button("Process Batch File", use_container_width=True, type="primary"):
        if batch_file is None:
            st.warning("Please upload a CSV or XLSX file first.")
        else:
            try:
                uploaded_df = load_uploaded_table(batch_file)
                structured_df = extractor.process_dataframe(
                    uploaded_df,
                    complaint_column_override=complaint_column_override.strip() or None,
                )
                st.session_state["structured_df"] = structured_df
                st.session_state["quality_df"] = build_quality_report(structured_df)
                st.session_state["data_source"] = "batch"
                st.session_state["batch_results_signature"] = current_batch_signature
                st.success(f"Processed {len(structured_df)} complaint record(s).")
            except Exception as exc:
                st.error(f"Batch processing failed: {exc}")

    structured_df = st.session_state.get("structured_df")
    quality_df = st.session_state.get("quality_df")
    data_source = st.session_state.get("data_source")

    if data_source == "batch" and structured_df is not None and quality_df is not None:
        render_section_header(
            "03",
            "Structured Output Preview",
            "Review the extracted complaint fields before validating and exporting the dataset.",
        )
        st.dataframe(structured_df, use_container_width=True, hide_index=True)
        render_quality_summary(structured_df, quality_df)
        render_export_section(structured_df, quality_df)


if __name__ == "__main__":
    main()
