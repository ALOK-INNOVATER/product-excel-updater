"""Configuration, column mappings, thresholds, and domain knowledge for matching."""

from dataclasses import dataclass, field


@dataclass(frozen=True)
class ColumnConfig:
    """Column header names (matched case-insensitively with whitespace stripping)."""

    # Product Details Excel columns
    prod_id: str = "product_id"
    prod_parent_name: str = "parent_product_name"
    prod_child_name: str = "child_product_name"
    prod_item_code: str = "item_code"
    prod_price: str = "price"
    prod_mrp: str = "mrp_price"
    prod_stock: str = "stock"
    prod_qty: str = "quantity"
    prod_unit: str = "unit"
    prod_type: str = "type"
    prod_category: str = "Category"
    prod_sub_category: str = "Sub-category"
    prod_brand: str = "Brand"
    prod_status: str = "Status"

    # Farmer Extract Excel columns
    farm_name: str = "Product name"
    farm_category: str = "Product Category"
    farm_ordered_qty: str = "Ordered Quantity"
    farm_delivered_qty: str = "Delivered Qnty"
    farm_unit: str = "Unit"
    farm_cost_price: str = "Cost Price"
    farm_pack_size: str = "Pack Size"
    farm_pack_count: str = "Count of Pack"
    farm_sale_price: str = "Sale Price"
    farm_mrp: str = "MRP"


@dataclass(frozen=True)
class MatchConfig:
    """Thresholds and scoring parameters for product matching."""

    auto_match_threshold: float = 0.86
    review_threshold: float = 0.62
    ambiguity_margin: float = 0.08
    token_match_floor: float = 0.78
    stock_mode: str = "pack"  # "pack" uses Count of Pack (Delivered / Pack Size); "delivered" uses raw Delivered Qnty
    allow_not_used_auto_update: bool = False


# Noise words/tags frequently appended to catalog product names that do not define the item identity.
CATALOG_NOISE_PHRASES: tuple[str, ...] = (
    "naturally grown",
    "naturally ripened",
    "naturally ripen",
    "homa certified organic",
    "certified organic",
    "zero residue certified",
    "zero residue",
    "heavy discounted",
    "discounted",
    "day after delivery",
    "pre-order",
    "pre order",
    "for curry",
    "traditionally made",
    "naturally",
    "natural",
    "organic",
    "subscribe",
    "weekly",
    "tue-fri",
    "tues-fri",
    "mon-thur",
    "tues_fri",
    "copy",
)

# Common English/Hindi/regional aliases & spelling variations for produce & grocery items.
# Each tuple represents equivalent terms for canonicalization / alias expansion.
SYNONYM_GROUPS: tuple[tuple[str, ...], ...] = (
    ("palak", "spinach"),
    ("cauliflower", "phool gobhi", "phool gobi", "gobhi", "gobi"),
    ("capsicum", "bell pepper", "shimla mirch"),
    ("mint", "pudina", "podina"),
    ("beetroot", "beet root", "chukandar", "beet"),
    ("raw banana", "green banana", "kaccha kela", "kachcha kela", "plantain"),
    ("papaya", "papita", "papeeta"),
    ("rose apple", "panneer", "paneer fruit", "jamrul", "chambakka"),
    ("water apple", "wax apple"),
    ("malbar", "malabar"),
    ("bottle gourd", "lauki", "ghiya", "doodhi"),
    ("ridge gourd", "jhingi", "turai", "tori"),
    ("drumstick", "moringa", "sahjan"),
    ("elephant foot yam", "suran", "jimikand", "ole"),
    ("sapota", "chikoo", "chiku"),
    ("coriander", "dhaniya", "cilantro"),
    ("fenugreek", "methi"),
    ("cucumber", "kheera", "kakdi"),
    ("brinjal", "eggplant", "baingan"),
    ("lady finger", "okra", "bhindi"),
    ("bitter gourd", "karela"),
    ("pumpkin", "kaddu", "bhopla"),
    ("sweet potato", "shakarkandi"),
    ("ginger", "adrak"),
    ("garlic", "lahsun"),
    ("onion", "pyaz", "kanda"),
    ("potato", "aloo"),
    ("tomato", "tamatar"),
)

# Stopwords stripped only during secondary noise cleaning (not core color/variety modifiers like 'yellow', 'red', 'raw', 'green').
DESCRIPTOR_STOPWORDS: frozenset[str] = frozenset({
    "fresh",
    "desi",
    "local",
    "from",
    "the",
    "and",
    "for",
    "with",
    "in",
    "on",
    "of",
    "leaves",
    "leaf",
    "pc",
    "pcs",
    "piece",
    "pieces",
    "bundle",
    "pack",
})

# Produce category compatibility groups.
PRODUCE_CATEGORIES: frozenset[str] = frozenset({
    "vegetables",
    "leafy vegetables",
    "salads",
    "fruits",
    "veggies & fruits",
    "mango",
    "mangoes",
})

# Categories that should never auto-match to fresh produce items.
NON_PRODUCE_CATEGORIES: frozenset[str] = frozenset({
    "personal care",
    "puja (prayer) samagri",
    "ready to eat",
    "ready to cook",
    "drinks",
    "pickles",
    "dairy products",
    "a2 milk",
    "festival special",
    "for eco-system",
    "groceries",
    "daals (lentils)",
    "grains-pulses",
    "rice",
    "millets",
    "spices-masala",
    "flours",
    "oils",
    "sweeteners",
    "snacks",
    "dry fruits",
})

# Hindi / colloquial pack size words seen in child_product_name -> (value, canonical_unit)
HINDI_PACK_MAP: dict[str, tuple[float, str]] = {
    "पाव": (250.0, "gm"),
    "ढाई सौ ग्राम": (250.0, "gm"),
    "ढाई सौ": (250.0, "gm"),
    "सौ ग्राम": (100.0, "gm"),
    "आधा किलो": (500.0, "gm"),
    "आधा लीटर": (500.0, "ml"),
    "पौने किलो": (750.0, "gm"),
    "पौने लीटर": (750.0, "ml"),
    "एक किलो": (1000.0, "gm"),
    "एक लीटर": (1000.0, "ml"),
    "सवा किलो": (1250.0, "gm"),
    "सवा लीटर": (1250.0, "ml"),
    "डेढ़ किलो": (1500.0, "gm"),
    "डेढ़ किलो": (1500.0, "gm"),
    "दो किलो": (2000.0, "gm"),
    "दो लीटर": (2000.0, "ml"),
    "ढाई किलो": (2500.0, "gm"),
    "तीन किलो": (3000.0, "gm"),
    "पांच किलो": (5000.0, "gm"),
    "पाँच किलो": (5000.0, "gm"),
    "एक": (1.0, "piece"),
    "दो": (2.0, "piece"),
}
