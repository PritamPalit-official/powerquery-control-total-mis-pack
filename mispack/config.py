"""Configuration, business rules R1-R6, and reference schema definitions."""

import re

ABS_TOLERANCE_GBP: float = 1.0
REL_TOLERANCE: float = 0.001

# R1: 5 digits followed by zero or more ASCII letters (excludes POST, DOT, M, BANK CHARGES, etc.)
STOCK_CODE_PATTERN = re.compile(r"^\d{5}[A-Za-z]*$")

MONTHS: list[str] = [
    "2010-07",
    "2010-08",
    "2010-09",
    "2010-10",
    "2010-11",
    "2010-12",
]

REGION_CONFIG: dict[str, dict[str, object]] = {
    "UK": {
        "layout": "A",
        "prefix": "UK",
        "ext": "csv",
        "countries": ["United Kingdom"],
        "weights": [1.0],
    },
    "Europe": {
        "layout": "B",
        "prefix": "EU",
        "ext": "xlsx",
        "countries": [
            "Germany",
            "France",
            "EIRE",
            "Netherlands",
            "Spain",
            "Switzerland",
            "Belgium",
        ],
        "weights": [0.27, 0.24, 0.19, 0.12, 0.08, 0.06, 0.04],
    },
    "Rest of World": {
        "layout": "C",
        "prefix": "ROW",
        "ext": "xlsx",
        "countries": ["Australia", "USA", "Japan", "Singapore", "Israel"],
        "weights": [0.34, 0.26, 0.18, 0.12, 0.10],
    },
}

ALL_COUNTRIES: list[str] = sorted(
    country for cfg in REGION_CONFIG.values() for country in cfg["countries"]  # type: ignore[misc]
)

BUSINESS_RULES: list[str] = [
    "R1  Count only product stock codes (5 digits plus optional letters). ASSUMPTION: this drops postage, fees and adjustments.",
    "R2  Count only lines with a price above zero.",
    "R3  An invoice starting with 'C' is a return and needs a negative quantity.",
    "R4  Any other line needs a positive quantity.",
    "R5  Orders = distinct non-return invoices. Gross revenue = quantity x price of those lines.",
    "R6  The Rest of World team sends daily summaries in GBP 000, so its revenue is rounded to about GBP 1 per cell: that is why the tolerance exists.",
]

KPI_DICTIONARY: list[tuple[str, str, str]] = [
    (
        "Gross revenue",
        "Sum of quantity x price over counted sale lines (rules R1-R4).",
        "Excludes postage and fees by assumption R1.",
    ),
    (
        "Returns",
        "Sum of the absolute value of counted return lines (invoices starting with C).",
        "Not netted against the original sale month.",
    ),
    (
        "Net revenue",
        "Gross revenue minus returns.",
        "Same caveat as returns.",
    ),
    (
        "Orders",
        "Distinct non-return invoices with at least one counted line.",
        "Rest of World reports orders per day in its summary.",
    ),
    (
        "Average order value",
        "Gross revenue divided by orders.",
        "Hides the spread between small and very large orders.",
    ),
    (
        "Return rate",
        "Returns divided by gross revenue.",
        "Value-based, not count-based.",
    ),
]

NON_PRODUCT_CODES: list[tuple[str, str, float]] = [
    ("POST", "POSTAGE", 18.00),
    ("DOT", "DOTCOM POSTAGE", 24.50),
    ("M", "Manual", 15.00),
    ("BANK CHARGES", "Bank Charges", 12.00),
    ("CRUK", "CRUK Commission", 9.50),
]

SKU_CATALOG: list[tuple[str, str, float]] = [
    ("85123A", "WHITE HANGING HEART T-LIGHT HOLDER", 2.95),
    ("22423", "REGENCY CAKESTAND 3 TIER", 12.75),
    ("47566", "PARTY BUNTING", 4.95),
    ("84879", "ASSORTED COLOUR BIRD ORNAMENT", 1.69),
    ("22720", "SET OF 3 CAKE TINS PANTRY DESIGN", 4.95),
    ("21212", "PACK OF 72 RETROSPOT CAKE CASES", 0.55),
    ("22086", "PAPER CHAIN KIT 50'S CHRISTMAS", 2.95),
    ("22457", "NATURAL SLATE HEART CHALKBOARD", 2.95),
    ("23298", "SPOTTY BUNTING", 4.95),
    ("22197", "POPCORN HOLDER", 0.85),
    ("22469", "HEART OF WICKER SMALL", 1.65),
    ("22960", "JAM MAKING SET WITH JARS", 4.25),
    ("20725", "LUNCH BAG RED RETROSPOT", 1.65),
    ("22383", "LUNCH BAG SUKI DESIGN", 1.65),
    ("21731", "RED TOADSTOOL LED NIGHT LIGHT", 1.65),
]
