"""Dictionary and keyword mappings used by the extraction engine."""

BANK_ALIASES = {
    "Canadia Bank": ["canadia bank", "canadia", "cnb"],
    "ABA Bank": ["aba bank", "aba"],
    "ACLEDA Bank": ["acleda bank", "acleda"],
    "Wing Bank": ["wing bank", "wing"],
    "Sathapana Bank": ["sathapana bank", "sathapana"],
    "Prince Bank": ["prince bank", "prince"],
    "KB Prasac Bank": ["kb prasac bank", "prasac", "kb prasac"],
    "Chip Mong Bank": ["chip mong bank", "chip mong"],
    "Maybank": ["maybank"],
    "Phillip Bank": ["phillip bank", "phillip"],
    "UCB Bank": ["ucb bank", "union commercial bank", "ucb"],
    "TrueMoney": ["truemoney", "true money"],
}

CURRENCY_ALIASES = {
    "USD": ["usd", "us dollar", "dollar", "$"],
    "KHR": ["khr", "riel", "khmer riel"],
    "THB": ["thb", "baht"],
    "EUR": ["eur", "euro"],
    "GBP": ["gbp", "pound"],
}

BILLER_ALIASES = {
    "Electricite du Cambodge": ["electricite du cambodge", "edc", "electricity bill"],
    "Phnom Penh Water Supply Authority": [
        "phnom penh water supply authority",
        "ppwsa",
        "water bill",
    ],
    "Smart Axiata": ["smart axiata", "smart"],
    "Metfone": ["metfone"],
    "Cellcard": ["cellcard"],
    "TrueMoney": ["truemoney", "true money"],
    "Nham24": ["nham24"],
    "EZECOM": ["ezecom"],
    "Digi": ["digi"],
    "Pi Pay": ["pi pay", "pipay"],
    "School Fee": ["school fee", "tuition"],
    "Insurance Payment": ["insurance", "premium"],
}

CARD_ISSUE_TYPE_ALIASES = {
    "Card Retained": ["card retained", "card captured", "kept by atm", "atm kept card"],
    "Card Declined": ["card declined", "declined", "decline"],
    "Damaged Card": ["damaged card", "broken card", "cannot read card"],
    "Expired Card": ["expired card", "card expired"],
    "Lost Card": ["lost card", "misplaced card"],
    "Stolen Card": ["stolen card"],
    "Blocked Card": ["blocked card", "card blocked", "hotlisted"],
    "Card Not Received": ["card not received", "did not receive card"],
}

CARD_TYPE_ALIASES = {
    "Visa Debit": ["visa debit"],
    "Visa Credit": ["visa credit"],
    "Mastercard Debit": ["mastercard debit", "master debit"],
    "Mastercard Credit": ["mastercard credit", "master credit"],
    "ATM Card": ["atm card", "local card"],
}

PHONE_OS_ALIASES = {
    "Android": ["android"],
    "iOS": ["ios", "iphone", "ipad", "apple ios"],
    "HarmonyOS": ["harmonyos", "harmony os"],
}

PHONE_MODEL_ALIASES = {
    "iPhone": ["iphone", "iphone 11", "iphone 12", "iphone 13", "iphone 14", "iphone 15"],
    "Samsung Galaxy": ["samsung galaxy", "galaxy", "samsung"],
    "Oppo": ["oppo"],
    "Vivo": ["vivo"],
    "Huawei": ["huawei"],
    "Xiaomi / Redmi": ["xiaomi", "redmi"],
    "Realme": ["realme"],
}

LOCATION_ALIASES = {
    "Phnom Penh": ["phnom penh", "pp"],
    "Siem Reap": ["siem reap"],
    "Battambang": ["battambang"],
    "Sihanoukville": ["sihanoukville", "kompong som"],
    "Kampong Cham": ["kampong cham", "kompong cham"],
    "Bavet": ["bavet"],
    "Poipet": ["poipet"],
    "Takeo": ["takeo"],
    "Kandal": ["kandal"],
    "Canadia Bank Head Office": ["head office", "main branch"],
    "Aeon Mall Phnom Penh": ["aeon mall", "aeon 1", "aeon mall phnom penh"],
    "Airport Branch": ["airport branch", "airport"],
}

ATM_LOCATION_ALIASES = {
    "Canadia Bank Head Office ATM": ["head office atm", "main branch atm"],
    "Aeon Mall ATM": ["aeon mall atm", "aeon atm"],
    "Airport ATM": ["airport atm"],
    "Phnom Penh ATM": ["phnom penh atm"],
    "Siem Reap ATM": ["siem reap atm"],
    "Battambang ATM": ["battambang atm"],
}

CATEGORY_KEYWORDS = {
    "Fund Transfer": [
        "transfer",
        "send money",
        "beneficiary",
        "recipient",
        "not received",
        "not credited",
        "not getting the funds",
        "receiver not getting",
        "receiver not receive",
        "duplicate debit",
    ],
    "Mobile Banking": [
        "mobile banking",
        "mb",
        "app",
        "login",
        "otp",
        "crash",
        "version",
        "device",
    ],
    "Card Services": [
        "card",
        "visa",
        "mastercard",
        "declined",
        "blocked",
        "expired",
    ],
    "ATM": [
        "atm",
        "cash not dispensed",
        "cash retract",
        "card retained",
        "machine",
    ],
    "Bill Payment": [
        "bill",
        "biller",
        "merchant",
        "utility",
        "electricity",
        "water",
        "payment failed",
    ],
    "QR / Merchant Payment": [
        "qr",
        "merchant",
        "scan",
        "merchant not credited",
        "khqr",
    ],
    "Fraud / Security": [
        "unauthorized",
        "fraud",
        "phishing",
        "scam",
        "security",
        "account takeover",
    ],
    "Account Services": [
        "account locked",
        "verification",
        "kyc",
        "account issue",
        "name update",
    ],
    "Service Quality": [
        "staff",
        "service",
        "response delay",
        "call center",
        "branch service",
    ],
}

SUBCATEGORY_RULES = {
    "Transfer Failure": {
        "category": "Fund Transfer",
        "keywords": [
            "transfer failed",
            "not received",
            "not credited",
            "failed transfer",
            "not getting the funds",
            "receiver not getting",
            "receiver not receive",
        ],
    },
    "Transfer Delay": {
        "category": "Fund Transfer",
        "keywords": ["transfer delayed", "pending transfer", "late transfer"],
    },
    "Duplicate Debit": {
        "category": "Fund Transfer",
        "keywords": ["duplicate debit", "double debit", "deducted twice"],
    },
    "Login Issue": {
        "category": "Mobile Banking",
        "keywords": ["cannot login", "login failed", "unable to login", "sign in"],
    },
    "OTP Issue": {
        "category": "Mobile Banking",
        "keywords": ["otp", "one time password", "code not received"],
    },
    "App Crash": {
        "category": "Mobile Banking",
        "keywords": ["app crash", "crash", "force close", "frozen app"],
    },
    "Version Compatibility": {
        "category": "Mobile Banking",
        "keywords": ["version", "after update", "not compatible", "unsupported device"],
    },
    "Cash Not Dispensed": {
        "category": "ATM",
        "keywords": ["cash not dispensed", "no cash", "atm did not dispense"],
    },
    "Card Retained": {
        "category": "ATM",
        "keywords": ["card retained", "atm kept card", "card captured"],
    },
    "ATM Cash Retract": {
        "category": "ATM",
        "keywords": ["cash retract", "money retracted", "took back cash"],
    },
    "Bill Payment Failed": {
        "category": "Bill Payment",
        "keywords": ["bill payment failed", "cannot pay bill", "biller failed"],
    },
    "Biller Amount Mismatch": {
        "category": "Bill Payment",
        "keywords": ["amount mismatch", "wrong amount billed", "incorrect bill amount"],
    },
    "QR Payment Failed": {
        "category": "QR / Merchant Payment",
        "keywords": ["qr payment failed", "scan failed", "khqr failed"],
    },
    "Merchant Not Credited": {
        "category": "QR / Merchant Payment",
        "keywords": ["merchant not credited", "merchant not receive"],
    },
    "Unauthorized Transaction": {
        "category": "Fraud / Security",
        "keywords": ["unauthorized", "fraud", "unknown transaction", "not mine"],
    },
    "Account Locked": {
        "category": "Account Services",
        "keywords": ["account locked", "locked account", "disabled account"],
    },
    "Service Complaint": {
        "category": "Service Quality",
        "keywords": ["staff rude", "bad service", "slow response", "service complaint"],
    },
}

ROOT_CAUSE_RULES = {
    "App Stability / Bug": ["app crash", "bug", "error", "freeze", "loading forever"],
    "Connectivity / Network": ["network", "timeout", "internet", "connection", "offline"],
    "Bank Integration / Routing": ["bank switch", "routing", "partner bank", "receiver bank issue"],
    "User Input / Beneficiary Error": ["wrong account", "wrong beneficiary", "mistyped", "incorrect number"],
    "ATM Device / Cash Handling": ["atm", "cash not dispensed", "card retained", "machine issue"],
    "Card Lifecycle / Card Status": ["blocked card", "expired card", "damaged card", "declined"],
    "Merchant / Biller Integration": ["biller", "merchant", "utility", "payment gateway"],
    "Fraud / Security": ["fraud", "unauthorized", "phishing", "scam", "security"],
    "System / Maintenance": ["maintenance", "system down", "service unavailable", "downtime"],
    "Insufficient Information": ["unknown", "not sure", "no detail"],
}

COMPLAINT_LEVEL_RULES = {
    "Critical": ["fraud", "unauthorized", "security", "account takeover", "large impact", "urgent"],
    "High": ["cash not dispensed", "duplicate debit", "card retained", "transfer failed", "system down"],
    "Medium": ["delay", "cannot login", "bill payment failed", "merchant not credited"],
    "Low": ["information", "question", "clarification", "feedback", "slow"],
}
