"""
ONLYAURA - Brand Ambassador demo data generator + LIVE DASHBOARD
================================================================
Single-file script.

What it does
  1. Creates/uses a local venv at <project>\.venv and installs deps
     (openpyxl, requests) if missing. Re-launches itself inside the venv.
  2. Fetches the LIVE catalog from onlyaura.com.pk/products.json
     (falls back to the saved snapshot if the network is unreachable).
  3. Classifies products, builds Store_Master / BA_Master, simulates
     180 sales rows (weekend-weighted, hot-seller-weighted).
  4. Writes ONLYAURA_BA_Demo_Data.xlsx (4 sheets).
  5. Starts a local HTTP server (default http://127.0.0.1:8765) and
     opens your default browser to an interactive Chart.js dashboard.
     The dashboard pulls /api/data every 5 s, so re-running the script
     updates the page automatically.

Run
  Just press Run in VS Code  ->  python onlyaura_generate.py
Optional flags
  --no-browser        don't open browser
  --port 9000         change dashboard port
  --out my.xlsx       custom Excel filename
"""
# ----------------------------------------------------------------------------
# 0. Project root + local venv bootstrap (Windows-friendly)
# ----------------------------------------------------------------------------
import os, sys, subprocess, pathlib

PROJECT_DIR = pathlib.Path(r"C:\Users\Hi\vsproject\ONLYAURA")
PROJECT_DIR.mkdir(parents=True, exist_ok=True)
VENV_DIR = PROJECT_DIR / ".venv"

def _venv_python(venv: pathlib.Path) -> pathlib.Path:
    return venv / ("Scripts/python.exe" if os.name == "nt" else "bin/python")

def _in_our_venv() -> bool:
    try:
        return pathlib.Path(sys.executable).resolve() == _venv_python(VENV_DIR).resolve()
    except Exception:
        return False

def _bootstrap_venv():
    """Create .venv, install deps, re-exec inside it."""
    if _in_our_venv():
        return
    py = _venv_python(VENV_DIR)
    if not py.exists():
        print(f"[bootstrap] Creating venv at {VENV_DIR} ...")
        subprocess.check_call([sys.executable, "-m", "venv", str(VENV_DIR)])
    # ensure deps
    needed = ["openpyxl", "requests"]
    try:
        subprocess.check_call([str(py), "-c", "import openpyxl, requests"],
                              stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except subprocess.CalledProcessError:
        print("[bootstrap] Installing dependencies (openpyxl, requests) ...")
        subprocess.check_call([str(py), "-m", "pip", "install", "--upgrade", "pip", "-q"])
        subprocess.check_call([str(py), "-m", "pip", "install", "-q", *needed])
    print(f"[bootstrap] Re-launching inside venv: {py}")
    os.chdir(PROJECT_DIR)
    os.execv(str(py), [str(py), os.path.abspath(__file__), *sys.argv[1:]])

if __name__ == "__main__":
    _bootstrap_venv()

# ----------------------------------------------------------------------------
# 1. Imports (now guaranteed inside venv)
# ----------------------------------------------------------------------------
import re, math, random, datetime as dt, json, threading, webbrowser, argparse
from collections import defaultdict, Counter
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

try:
    import requests
except ImportError:
    requests = None

# ----------------------------------------------------------------------------
# 2. CLI
# ----------------------------------------------------------------------------
ap = argparse.ArgumentParser()
ap.add_argument("--no-browser", action="store_true")
ap.add_argument("--port", type=int, default=8765)
ap.add_argument("--out", default="ONLYAURA_BA_Demo_Data.xlsx")
args = ap.parse_args()
OUT = str(PROJECT_DIR / args.out)
os.chdir(PROJECT_DIR)

# ----------------------------------------------------------------------------
# 3. Saved snapshot (fallback catalog) — same 299 SKUs as before
# ----------------------------------------------------------------------------
C = []
def T(title, price, st, slug=None): C.append((title, price, st, slug))

T("ONLY Retinol Facewash 150ML", 900, "I");T("ONLY Aloe Vera Shaving Foam 344gm", 1050, "I");T("ONLY Apple Cider Vinegar Facewash 150ML", 1150, "I", "only-apple-cider-vinegar-face-wash-150ml");T("ONLY Argan Oil Moisturizing Shampoo 500ml", 1400, "S");T("ONLY AURA COCOA BUTTER PETROLEUM JELLY", 180, "I", "only-aura-cocoa-butter-jelly");T("ONLY AURA ORIGINAL PETROLEUM JELLY", 180, "I", "only-aura-original-jelly");T("ONLY AURA VITAMIN E PETROLEUM JELLY", 180, "I", "only-aura-vitamin-e-jelly");T("ONLY Avocado Kids Shampoo 350ml", 850, "I");T("ONLY Avocado Serum And Lotion 200ml", 1400, "I", "only-avacado-serum-and-lotion-200ml");T("ONLY Avocado Smoothing Shampoo 500ml", 1400, "S");T("ONLY Biotin Strengthening Shampoo 500ml", 1400, "S");T("ONLY Blueberry Kids Shampoo 350ml", 850, "I");T("ONLY Cherry Serum And Lotion 200ml", 1350, "S");T("ONLY Color Care Shampoo 500ml", 1400, "S");T("ONLY Gel Cream 50ML", 1000, "I");T("ONLY Keratin Repair Shampoo 500ml", 1400, "S");T("ONLY Lemon Shaving Foam 344gm", 1050, "I");T("ONLY Mango Kids Shampoo 350ml", 850, "S");T("Only Olive Nourishing Shampoo 500ml", 1400, "S");T("ONLY Papaya Serum And Lotion 200ml", 1400, "S");T("ONLY Pepper Mint Mouth Spray 20ml", 300, "I");T("ONLY Rose Facewsah 150ML", 900, "I", "only-rose-facewash-150ml");T("ONLY Salicylic Acid Facewash 150ML", 900, "I");T("ONLY Sensitive Shaving Foam 344gm", 1195, "I");T("Only Shea Butter Restores Shampoo 500ml", 1400, "S");T("ONLY Spearmint Mouth Spray20ml", 300, "I", "only-spearmint-mouth-spray-20ml");T("ONLY Strawberry Kids Shampoo 350ml", 850, "S");T("ONLY Vitamin C Gel Facewash 150ML", 900, "I");T("ONLY Vitamin C Hand Cream 80ml", 900, "S");T("Only Vitamin C Purifying Shampoo 500ml", 1400, "S");T("ONLY Watermelon Serum And Lotion 200ML", 1400, "S");T("ONLYAURA Acne Facewash 100ML", 450, "S");T("ONLYAURA ADVANCE MAKEUP BRUSH SET (LIMITED ADDITION)(SF07), 102.8G", 1799, "I", "onlyaura-advance-makeup-brush-set-limited-additionsf07-102-8g");T("ONLYAURA Avocado Facial Cleanser 150ML", 900, "I");T("ONLYAURA Camellia Soothing Facial Cleanser 100ML", 1000, "S");T("ONLYAURA EVERYDAY ESSENTIAL 5 IN 1 PRO SET (RT05SET), 120G", 1700, "I");T("ONLYAURA Lemon Facial Cleanser 150ML", 900, "I");T("ONLYAURA Mango Facial Cleanser 150ML", 900, "I");T("ONLYAURA Multi Peptide Serum 30ml", 1300, "S");T("ONLYAURA Silk Restoring Body Lotion", 1550, "S");T("ONLYAURA SWEETHEARTTRIANGULAR POWDER PUFFS (3FP), 15G", 220, "I");T("ONLYAURA Whitening Facial Cleanser 100ML", 1000, "S");T("ONLYAURA 16-IN-1 MANICURE SET TZ519-2 1PCS", 1850, "I");T("ONLYAURA 24K GOLD SERUM 30ML", 900, "I");T("ONLYAURA 3-IN-1 MANICURE SET TZ043-2 1PCS", 350, "I");T("ONLYAURA 4-IN-1 KIDS MANICURE SET (BTZ013)", 850, "I");T("ONLYAURA 4-IN-1 KIDS MANICURE SET YY123", 850, "I");T("ONLYAURA 4-IN-1 MANICURE SET TZ033 1PCS", 500, "I");T("ONLYAURA 4-IN-1 PEDICURE SET (JX003)", 1100, "I");T("ONLYAURA 5-IN-1 MAKEUP BRUSH SET (HZS021)", 1500, "I");T("ONLYAURA 5-IN-1 MAKEUP BRUSH SET HZS003", 850, "I");T("ONLYAURA 7-IN-1 MAKE UP BRUSH SET (HZS039)", 1650, "I");T("ONLYAURA 7-IN-1 MAKE UP BRUSH SET HZS042", 1550, "I");T("ONLYAURA 7-IN-1 MANICURE SET TZ172 1PCS", 850, "I");T("ONLYAURA 7.5 BARBER SCISSOR 1PC", 400, "S");T("ONLYAURA 8-IN-1 MANICURE SET TZ402 1PCS", 1000, "I");T("ONLYAURA Abeille Restoring Serum 30ml", 1300, "I");T("ONLYAURA ACNE ZERO SERUM 30ML", 900, "I");T("ONLYAURA AHA/BHA Serum 30ML", 1300, "I");T("ONLYAURA ALOE VERA & VITAMIN E FACE WAX STRIPS 24'S", 600, "I");T("ONLYAURA ALOE VERA GREEN TEA NOSE WAX STRIPS 6'S", 500, "I");T("ONLYAURA ALOEVERA SUNSCREEN SPF60+ 200ML", 1400, "I");T("ONLYAURA ALPHA HYDROXY ACIDS FACIAL SCRUB", 950, "S");T("Onlyaura Amino Acid Facewash 150ml", 1000, "I", "only-niacinamide-hyaluronic-face-wash-150ml");T("ONLYAURA ANTI DANDRUFF SHAMPOO 400ML", 1150, "I");T("ONLYAURA ANTI HAIRFALL SHAMPOO 400ML", 1150, "S");T("ONLYAURA Apple Hair Black Shampoo 400ml", 1500, "S");T("ONLYAURA Aquapure Facewash 150ML", 1000, "I");T("ONLYAURA ARGAN OIL SULFATE FREE CONDITIONER 480ML", 1650, "I", "onlyaura-argan-oil-sulphate-free-conditioner-480ml");T("ONLYAURA ARGAN OIL SULFATE FREE SHAMPOO 480ML", 1650, "I", "onlyaura-argan-oil-sulphate-free-shampoo-480ml");T("ONLYAURA Avocado Body Lotion", 1550, "S");T("ONLYAURA AVOCADO HAND CREAM 80ML", 900, "I", "only-avocado-hand-cream-80ml");T('ONLYAURA BARBER SCISSOR 6.5"', 280, "S");T("ONLYAURA BATH GLOVE BH501 2PCS", 275, "S");T("ONLYAURA BATH PUFF BH001 1PCS", 300, "S");T("ONLYAURA BERRY BLAST KIDS 2IN1 SHAMPOO+SHOWERGEL 400ML", 900, "S");T("ONLYAURA BIG POWDER PUFF PUFF12", 180, "I");T("ONLYAURA Black Caster Oil Shampoo 300ML", 1400, "S");T("ONLYAURA Blueberry Bodywash 400ml", 1050, "S");T("ONLYAURA BODY LOTION NIACINAMIDE & VITAMIN C EXTRACT 400ML", 1550, "S", "onlyaura-brightening-body-lotion");T("ONLYAURA BODY RAZOR 2PCS #SJ3140A", 820, "I");T("ONLYAURA Bright Skin FaceWash 100ML", 450, "I");T("ONLYAURA BRIGHTENING BOOST SERUM 30ML", 900, "S");T("ONLYAURA Care Intensive Body Lotion", 1550, "S");T("ONLYAURA Caviar Revitalizing Shampoo 300ml", 1400, "I");T("ONLYAURA CENTELLA ASIATICA EXTRACT FACIAL CLEANSER 150ML", 950, "I");T("ONLYAURA Centella Asiatica Facewash 150ML", 1000, "I");T("ONLYAURA CERAMIDES FACIAL CLEANSER 150ML", 950, "I");T("ONLYAURA CHARCOAL FACE WAX STRIPS 24'S", 600, "I");T("ONLYAURA Charcoal Facewash 100ML", 450, "I");T("Onlyaura Charcoal Facewash 150ML", 1000, "S", "only-charcoal-facewash-150ml");T("ONLYAURA CHARCOAL NOSE WAX STRIPS 6'S", 500, "I");T("ONLYAURA Cherry Lip Balm 12g", 350, "S");T("ONLYAURA CLASSIC CLEAN SHAMPOO 400ML", 1150, "I");T("ONLYAURA Coco Butter Lip Balm 12g", 350, "I");T("ONLYAURA COCO SPLASH KIDS 2IN1 SHAMPOO+SHOWERGEL 400ML", 900, "I");T("ONLYAURA COCOA HAND CREAM 80ML", 900, "I");T("ONLYAURA Coconut Water Body Lotion", 1550, "I");T("ONLYAURA COFFEE GROUNDS FACIAL SCRUB", 950, "S");T("ONLYAURA COLLAGEN AMPOULE PAD 100PCS", 2000, "S");T("ONLYAURA COSMETIC & TOILTRIES BAG 3361# BLACK", 1500, "I");T("ONLYAURA COSMETIC & TOILTRIES BAG 3362# BLACK", 1250, "S");T("ONLYAURA COSMETIC BAG 1008-367# PINK PU MATERIAL", 1350, "I");T("ONLYAURA COSMETIC BAG 5003-323# BLACK PU+PVC MATERIAL", 1750, "I");T("ONLYAURA COSMETIC MIRROR X081 1PCS", 400, "I");T("ONLYAURA CUSHION HAIRBRUSH BLACK COLOR 9551E-H", 750, "I");T("ONLYAURA CUSHION HAIRBRUSH WHITE COLOR 9551G-S", 750, "I");T("ONLYAURA CUTICLE SCISSOR SS (HC111C) 9GM", 275, "I");T("ONLYAURA CUTICLE TRIMMER PS + SS (E478) 2GM", 1800, "I");T("ONLYAURA DETANGLING HAIRBRUSH GREEN PB440066", 650, "I");T("ONLYAURA DETANGLING HAIRBRUSH GREEN PF140039", 1050, "I");T("ONLYAURA DETANGLING HAIRBRUSH PB440049", 650, "I");T("ONLYAURA DOUBLE SIDED FOOT FILER BAMBOO SND PAPER(HF756)1PCS", 400, "I", "onlyaura-double-sided-foot-filer-bamboo-snd-paperhf7561pcs");T("ONLYAURA DOUBLE SIDED FOOT FILER PP+ SAND PAPER (HF724) 1PCS", 400, "I");T("ONLYAURA DOUBLE SIDED FOOT FILER PS (HF256) 1PCS", 400, "I");T("OnlyAura Double Sided Foot Filer PS + SS (HF775),", 600, "I");T("ONLYAURA DOUBLE SIDED FOOT FILER PS + STAINLESS STEELR (HF746-1 106GM", 650, "I");T("ONLYAURA EVEN TONE JOJOBA SEED OIL HAND CREAM 80ML", 900, "I", "only-even-tone-jojoba-hand-cream-80ml");T("ONLYAURA EXFOLIATING FOOT FILE F3710A", 400, "I");T("ONLYAURA FACEWASH PUFF 2-PCS SET CS010", 390, "I");T("ONLYAURA FACEWASH PUFF FF501 1PCS", 390, "I");T("ONLYAURA FACIAL SHEET MASK 23ML - ORGANIC RICE", 750, "I");T("ONLYAURA FACIAL SHEET MASK 23ML - BRIGHTENING & GLOWING", 750, "I");T("ONLYAURA FACIAL SHEET MASK 23ML - VITAMIN C", 750, "I");T("ONLYAURA FACIAL SHEET MASK 23ML CHARCOAL - PORE REFINING", 750, "I");T("ONLYAURA FACIAL SHEET MASK 23ML HYALURONIC ACID", 750, "I");T("ONLYAURA FACIAL SHEET MASK 23ML RETINOL -ANTI AGING", 750, "I");T("ONLYAURA FELXIABLE HAIRBRUSH BROWN COLOR 6231", 650, "I");T("ONLYAURA FELXIABLE HAIRBRUSH BROWN COLOR 6232", 800, "I");T("ONLYAURA FINGER AIR CUSHION BEAUTY BLENDER 4PCS PUFF08", 220, "I");T("ONLYAURA FOLDING EYEBROW RAZOR 3PCS #SJ3127A 1'S", 400, "I");T("ONLYAURA Golden Oilve Shampoo 300ml", 1400, "I");T("ONLYAURA GRAPE GIGGLES KIDS 2IN1 SHAMPOO+SHOWERGEL 400ML", 900, "I");T("ONLYAURA HAIR ROLLER 3-PCS YY135", 350, "I");T("ONLYAURA HAIR ROLLER 4-PCS YY134", 500, "I");T("ONLYAURA HAND CREAM NIACINAMIDE 80ML", 900, "I", "only-niacinamide-hand-cream-80ml");T("ONLYAURA HANDY COSMETIC MIRROR LS0303 1PCS", 350, "I");T("ONLYAURA HEAD MASSAGER FREY COLOR 6279", 650, "I");T("ONLYAURA HONEY & LEMON BODY WAX STRIPS 20S+2W", 850, "I");T("ONLYAURA HYALURONIC ACID FACE SERUM", 1300, "I", "only-aura-hyaluronic-acid-face-serum");T("ONLYAURA Hyaluronic Acid Serum 30ML", 1300, "I");T("ONLYAURA Kaffie Lime Energizing Shampoo 300ml", 1400, "I");T("ONLYAURA KIDS HAIRBRUSH PURPLE COLOR 8725", 550, "I");T("ONLYAURA KIDS-SAFE SCISSOR SS + PP (SB110) 1PCS", 170, "I");T("ONLYAURA LAVENDER OIL BODY WAX STRIPS 20S+2W", 850, "I");T("ONLYAURA Lavender Shower Gel 400ml", 1050, "I");T("ONLYAURA LOTUS FLOWER, ALOE VERA & BODY WAX STRIPS 20S+2W", 850, "I");T("ONLYAURA MADECASSOSIDE BLEMISH PAD 100PCS", 2000, "I");T("ONLYAURA MAKEUP BRUSH (HZS605-1) 1PCS", 300, "I");T("ONLYAURA MAKEUP BRUSH JB20W", 220, "I");T("ONLYAURA MAKEUP BRUSH SET WITH POUCH (WB10), 186.2G", 2500, "I");T("ONLYAURA MAKEUP POWDER PUFF04 2PCS", 180, "I");T("ONLYAURA MAKEUP PUFF 2-PCS FF102", 170, "I");T("ONLYAURA MAKEUP PUFF 2-PCS SET FF222", 290, "I");T("ONLYAURA MAKEUP SPONGE (HZS312) 10GM", 200, "I");T("ONLYAURA MAKEUP SPONGE 7-PCS SET WITH BOTTLE (FF707) 78G", 850, "I");T("ONLYAURA MASK MAKEUP BRUSH HZS609 1PCS", 200, "I");T("ONLYAURA MINERAL SUNSCREEN SPF50 150ML", 1100, "I");T("ONLYAURA MIRACLE POWDER BEAUTY BLENDER RT03", 200, "I");T("ONLYAURA NAIL CLIPPER CS (T6613) 1PCS", 220, "I");T("ONLYAURA NAIL CLIPPER CS (T6625-9) 1PCS", 250, "I");T("ONLYAURA NAIL CLIPPER CS (T6626-18) 1PCS", 250, "I");T("ONLYAURA NAIL CLIPPER CS (T6626-9) 1PCS", 250, "I");T("ONLYAURA NAIL CLIPPER CS (T6631-5) 1PCS", 220, "I");T("ONLYAURA NAIL CLIPPER CS + ABS (T6625-11) 1PCS", 250, "I");T("ONLYAURA NAIL FILER PS + IRON (HF247) 72x5.3GM", 3100, "I");T("ONLYAURA NAIL FILER WOODEN (HF299)72x 2GM", 850, "I", "onlyaura-nail-filer-wooden-hf29972x-2gm");T("ONLYAURA NATURE SHIELD SPF50+ 150ML", 1100, "I");T("Onlyaura Niacinamide and Hyaluronic Facewash 150ML", 1000, "I", "only-niacinamide-hyaluronic-face-wash-150ml-1");T("ONLYAURA Oatmeal Facial Cleanser 150ML", 900, "I");T("ONLYAURA Oil Control Facewash 100ML", 450, "I");T("ONLYAURA ORANGE EXTRACT VITAMIN C NOSE WAX STRIPS 6'S", 500, "I");T("ONLYAURA OVAL CUSHION HAIRBRUSH WHITE 9551E-I", 900, "I");T("ONLYAURA OVAL PADDLE HAIRBRUSH BLACK 9551I-K", 800, "I");T("ONLYAURA OVAL PADDLE HAIRBRUSH SPARY COLOR 9551G-Z", 850, "I");T("ONLYAURA PADDLE HAIRBRUSH BLACK COLOR 2288E-H", 750, "I");T("ONLYAURA PADDLE HAIRBRUSH WHITE COLOR 2288H-H", 1050, "I");T("ONLYAURA PADDLE HAIRBRUSH WHITE COLOR 9551H-H", 1050, "I");T("ONLYAURA PANTHENOL FACIAL CLEANSER 150ML", 950, "I");T("ONLYAURA Papaya Facial Cleanser. 150ML", 900, "I");T("ONLYAURA PEDICURE STONE SILICON DIOXIDE HF723 1PCS", 350, "I");T("ONLYAURA Pineapple Facewash 150ML", 1000, "I");T("ONLYAURA Purifying & Hydrating Rivitalizing Gel", 1000, "I");T("ONLYAURA Refreshing Facewash 150ML", 1000, "I");T("ONLYAURA Refreshing Mint Body Lotion", 1550, "I");T("ONLYAURA Retinol Bodywash 400ml", 1050, "I");T("ONLYAURA ROUND HAIRBRUSH PINK COLOR 2012G-D", 700, "I");T("ONLYAURA SCALP BOOSTER 2 IN 1 SHAMPOO 400ML", 1150, "I");T("ONLYAURA SHEA BUTTER BODY WAX STRIPS 20S+2W", 850, "I");T("ONLYAURA SHOWER HAIRBRUSH 8960", 650, "I");T("ONLYAURA SILKSOFT TRIPLE BLADE 2S RAZZOR WOMEN (KL-R308L)", 350, "I");T("ONLYAURA SQUARE PADDLE HAIRBRUSH SPARY COLOR 2288G-Z", 900, "I");T("ONLYAURA SQUARE VENDT HAIRBRUSH WHITE 3011E-I", 850, "I");T("ONLYAURA SQUARE VENT HAIRBRUSH WHITE COLOR 3011H-H", 950, "I");T("ONLYAURA SQUARE VENTED HAIRBRUSH PINK 3011G-D", 700, "I");T("ONLYAURA Stabilizing Facewash 150ML", 1000, "I");T("ONLYAURA STRAWBERRY SMILES KIDS 2IN1 SHAMPOO+SHOWERGEL 400ML", 900, "I");T("ONLYAURA Sunblock SPF60", 450, "I");T("ONLYAURA Sunblock SPF90", 450, "I");T("ONLYAURA TUNNEL VENT HAIRBRUSH BLACK 9552I-K", 750, "I");T("ONLYAURA TWEEZER SS (HS484) 1PCS", 290, "I");T("ONLYAURA VENT HAIRBRUSH BROWN COLOR 8882", 650, "I");T("ONLYAURA Vitamin C Lip Balm 12g", 350, "I");T("ONLYAURA VITAMIN C SERUM 30ML", 900, "I");T("ONLYAURA VITAMIN E SERUM 30ML", 900, "I");T("ONLYAURA VOLUMIZING SHAMPOO 400ML", 1150, "I");T("ONLYAURA WATERMELON WAVE KIDS 2IN1 SHAMPOO+SHOWERGEL 400ML", 900, "I");T("ONLYAURA WITCH HAZEL EXTRACT FACIAL CLEANSER 150ML", 950, "I");T("ONLYAURA WITCH HAZEL NOSE WAX STRIPS 6'S", 500, "I");T("Onlyaura Yeast Elastic Facewash 150ML", 1000, "I", "only-yeast-elastin-facewash-150ml")

# ----------------------------------------------------------------------------
# 4. LIVE catalog scraper
# ----------------------------------------------------------------------------
def scrape_live(base="https://onlyaura.com.pk"):
    if requests is None:
        raise RuntimeError("`requests` is not installed inside the venv.")
    items, page = [], 1
    while True:
        r = requests.get(f"{base}/products.json",
                         params={"limit": 250, "page": page},
                         headers={"User-Agent": "Mozilla/5.0"}, timeout=30)
        r.raise_for_status()
        ps = r.json().get("products", [])
        if not ps:
            break
        for p in ps:
            try:
                reg = min(
                    float(v["compare_at_price"]) if v.get("compare_at_price")
                    and float(v["compare_at_price"]) > float(v["price"])
                    else float(v["price"])
                    for v in p["variants"]
                )
            except Exception:
                continue
            items.append((
                p["title"].strip(),
                int(reg),
                "I" if any(v.get("available") for v in p["variants"]) else "S",
                p["handle"],
            ))
        page += 1
    return items

LIVE_OK = False
try:
    print("[catalog] Fetching LIVE catalog from onlyaura.com.pk ...")
    C = scrape_live()
    LIVE_OK = True
    print(f"[catalog] LIVE catalog: {len(C)} products")
except Exception as e:
    print(f"[catalog] Live fetch failed ({e}). Using saved snapshot ({len(C)} products).")

# ----------------------------------------------------------------------------
# 5. Classification
# ----------------------------------------------------------------------------
BASE = "https://onlyaura.com.pk/products/"

def slugify(t):
    t = t.lower().replace("'", "")
    return re.sub(r"[^a-z0-9]+", "-", t).strip("-")

def classify(title):
    t = title.lower()
    if "kids" in t:
        if "shampoo+showergel" in t or "2in1" in t: return ("Kids Care", "Kids Shampoo & Shower Gel")
        if "shampoo" in t:   return ("Kids Care", "Kids Shampoo")
        if "manicure" in t:  return ("Kids Care", "Kids Manicure Set")
        if "hairbrush" in t: return ("Kids Care", "Kids Hair Brush")
        if "scissor" in t:   return ("Kids Care", "Kids Scissor")
    if "wax strips" in t:      return ("Personal Care", "Wax & Strips")
    if "razor" in t or "razzor" in t: return ("Accessories", "Razors")
    if "serum and lotion" in t: return ("Personal Care", "Body Lotion")
    if "sheet mask" in t:      return ("Skin Care", "Sheet Mask")
    if "scrub" in t:           return ("Skin Care", "Face Scrub")
    if re.search(r"\bpad\b", t): return ("Skin Care", "Toning Pad")
    if "serum" in t:           return ("Skin Care", "Face Serum")
    if "sunblock" in t or "sunscreen" in t or "spf" in t: return ("Skin Care", "Sunblock")
    if "gel cream" in t or "rivitalizing gel" in t: return ("Skin Care", "Cream")
    if "facewash brush" in t or "facewash puff" in t: return ("Accessories", "Face Cleansing Tools")
    if "facewash" in t or "facewsah" in t or "facial cleanser" in t: return ("Skin Care", "Facewash")
    if "conditioner" in t:     return ("Hair Care", "Conditioner")
    if "heat protect spray" in t: return ("Hair Care", "Hair Spray")
    if "hair mask" in t:       return ("Hair Care", "Hair Mask")
    if "shampoo" in t:         return ("Hair Care", "Shampoo")
    if "body lotion" in t:     return ("Personal Care", "Body Lotion")
    if "bodywash" in t or "shower gel" in t: return ("Personal Care", "Body Wash")
    if "shaving foam" in t:    return ("Personal Care", "Shaving Foam")
    if "hand cream" in t:      return ("Personal Care", "Hand Cream")
    if "lip balm" in t:        return ("Personal Care", "Lip Balm")
    if "mouth spray" in t:     return ("Personal Care", "Mouth Spray")
    if "petroleum jelly" in t: return ("Personal Care", "Petroleum Jelly")
    if "bath" in t:            return ("Accessories", "Bath Accessories")
    if "cosmetic" in t and "bag" in t: return ("Accessories", "Cosmetic Bags")
    if "mirror" in t:          return ("Accessories", "Beauty Tools")
    if "makeup brush" in t or "make up brush" in t: return ("Accessories", "Makeup Brushes")
    if "puff" in t or "sponge" in t or "beauty blender" in t: return ("Accessories", "Makeup Sponges & Puffs")
    if "hairbrush" in t or "hair brush" in t or "comb" in t or "roller" in t or "head massager" in t:
        return ("Accessories", "Hair Tools")
    if any(k in t for k in ("cuticle","manicure","pedicure","nail","foot file","foot filer")):
        return ("Accessories", "Manicure & Pedicure")
    if "scissor" in t:         return ("Accessories", "Scissors")
    if "tweezer" in t or "eyelash curler" in t or "pro set" in t: return ("Accessories", "Beauty Tools")
    raise ValueError("Unclassified: " + title)

products = []
for i, (title, price, st, slug) in enumerate(C, 1):
    try:
        cat, sub = classify(title)
    except ValueError:
        cat, sub = "Uncategorised", "Other"
    products.append(dict(
        SKU_ID=f"SKU-{i:03d}", Product_Name=title, Category=cat, Sub_Category=sub,
        Unit_Price_PKR=price,
        Website_Stock_Status="In Stock" if st == "I" else "Sold Out",
        Product_URL=BASE + (slug or slugify(title)),
    ))

# ----------------------------------------------------------------------------
# 6. Masters
# ----------------------------------------------------------------------------
stores = [
    ("S01", "Emporium Mall", "Lahore", "Central"),
    ("S02", "Packages Mall", "Lahore", "Central"),
    ("S03", "Dolmen Mall Clifton", "Karachi", "South"),
    ("S04", "LuckyOne Mall", "Karachi", "South"),
    ("S05", "The Centaurus Mall", "Islamabad", "North"),
]
bas = [
    ("BA01", "Ayesha Khan",  "S01", 170000, dt.date(2023, 3, 6),  1.06, 36, (0.40, 0.55)),
    ("BA02", "Sara Ahmed",   "S01", 160000, dt.date(2024, 1, 15), 0.78, 30, (0.30, 0.45)),
    ("BA03", "Hina Tariq",   "S02", 150000, dt.date(2023, 8, 21), 0.97, 34, (0.40, 0.55)),
    ("BA04", "Nimra Ali",    "S03", 140000, dt.date(2024, 6, 3),  0.83, 30, (0.30, 0.45)),
    ("BA05", "Zainab Malik", "S04", 180000, dt.date(2022, 11, 14), 0.72, 28, (0.30, 0.45)),
    ("BA06", "Mahnoor Raza", "S05", 120000, dt.date(2025, 4, 28), 0.50, 22, (0.25, 0.35)),
]
assert sum(b[6] for b in bas) == 180

# ----------------------------------------------------------------------------
# 7. Sales simulation
# ----------------------------------------------------------------------------
rng = random.Random(20261127)
start, end = dt.date(2026, 11, 1), dt.date(2026, 11, 27)
dates = [start + dt.timedelta(days=i) for i in range((end - start).days + 1)]
is_wkend = lambda d: d.weekday() in (4, 5, 6)
date_w = [1.5 if is_wkend(d) else 1.0 for d in dates]

instock = [p for p in products if p["Website_Stock_Status"] == "In Stock"]
if not instock:
    instock = products[:]

HOT_NAMES = ("retinol facewash 150ml", "vitamin c gel facewash",
             "niacinamide and hyaluronic facewash", "charcoal facewash 100ml")
def sku_weight(p):
    sub, t = p["Sub_Category"], p["Product_Name"].lower()
    w = {"Facewash":2.2,"Shampoo":1.6,"Face Serum":2,"Body Lotion":2,"Body Wash":2,"Sunblock":2,
         "Hand Cream":1.5,"Conditioner":1.5,"Lip Balm":1.5,"Kids Shampoo":1,"Kids Shampoo & Shower Gel":1,
         "Shaving Foam":1,"Sheet Mask":1,"Wax & Strips":0.7,"Cream":1,"Toning Pad":0.8,
         "Mouth Spray":0.8,"Petroleum Jelly":0.8,"Hair Spray":1,"Hair Mask":1}.get(sub)
    if w is None:
        w = 0.15 if p["Category"] in ("Accessories", "Kids Care") else 0.8
    if any(h in t for h in HOT_NAMES):
        w += 1.5
    return w
sku_w = [sku_weight(p) for p in instock]

def build(seed):
    r = random.Random(seed)
    rows = []
    for ba_id, name, store, target, hire, ach, nrows, conv in bas:
        used, want, ba_rows = set(), target * ach, []
        while len(ba_rows) < nrows:
            d = r.choices(dates, date_w)[0]
            p = r.choices(instock, sku_w)[0]
            if (d, p["SKU_ID"]) in used: continue
            used.add((d, p["SKU_ID"]))
            u = r.randint(3, 7) if is_wkend(d) else r.randint(1, 5)
            ba_rows.append(dict(BA_ID=ba_id, Store_ID=store, Date=d, p=p, units=u, conv=conv))
        cur = sum(x["p"]["Unit_Price_PKR"] * x["units"] for x in ba_rows)
        k = want / cur
        for x in ba_rows: x["units"] = max(1, round(x["units"] * k))
        for _ in range(4000):
            cur = sum(x["p"]["Unit_Price_PKR"] * x["units"] for x in ba_rows)
            diff = want - cur
            if abs(diff) <= want * 0.004: break
            x = r.choice(ba_rows); pr = x["p"]["Unit_Price_PKR"]
            if diff > 0 and pr <= diff + want * 0.004: x["units"] += 1
            elif diff < 0 and x["units"] > 1 and pr <= -diff + want * 0.004: x["units"] -= 1
        rows += ba_rows
    return rows

for seed in range(1, 500):
    rows = build(seed)
    if len({x["Date"] for x in rows}) == len(dates):
        break
else:
    raise SystemExit("no seed with full coverage")

rows.sort(key=lambda x: (x["Date"], x["BA_ID"], x["p"]["SKU_ID"]))
rr = random.Random(77)
sales = []
for i, x in enumerate(rows, 1):
    p, u = x["p"], x["units"]
    lo, hi = x["conv"]
    c = rr.uniform(lo, hi)
    demos = round(u / c)
    demos = max(demos, math.ceil(u / 0.55))
    demos = min(demos, math.floor(u / 0.25))
    sales.append(dict(
        Transaction_ID=f"TXN-{i:04d}", Date=x["Date"], BA_ID=x["BA_ID"], Store_ID=x["Store_ID"],
        SKU_ID=p["SKU_ID"], Product_Name=p["Product_Name"], Category=p["Category"],
        Unit_Price_PKR=p["Unit_Price_PKR"], Units_Sold=u, Total_Sales_PKR=p["Unit_Price_PKR"] * u,
        Customer_Demos_Given=demos))

# ----------------------------------------------------------------------------
# 8. Write workbook
# ----------------------------------------------------------------------------
GREEN, BAND = "2E5A44", "F1F6F3"
hfont = Font(name="Arial", bold=True, color="FFFFFF", size=10)
bfont = Font(name="Arial", size=10)
hfill = PatternFill("solid", fgColor=GREEN)
bfill = PatternFill("solid", fgColor=BAND)
thin  = Side(style="thin", color="D9E2DC")
border = Border(bottom=thin)

def write_sheet(ws, headers, data, widths, fmts=None, note=None):
    fmts = fmts or {}
    ws.append(headers)
    for c in ws[1]:
        c.font, c.fill = hfont, hfill
        c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 22
    for r_i, row in enumerate(data, 2):
        ws.append(row)
        for c_i, c in enumerate(ws[r_i], 1):
            c.font, c.border = bfont, border
            if r_i % 2 == 1: c.fill = bfill
            f = fmts.get(headers[c_i - 1])
            if f: c.number_format = f
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    if note:
        for cell, text in note.items():
            cm = Comment(text, "Data note"); cm.width, cm.height = 340, 140
            ws[cell].comment = cm

wb = Workbook()
ws = wb.active; ws.title = "Product_Master"
ph = ["SKU_ID","Product_Name","Category","Sub_Category","Unit_Price_PKR","Website_Stock_Status","Product_URL"]
write_sheet(ws, ph, [[p[h] for h in ph] for p in products], [10, 62, 15, 26, 16, 22, 78],
    fmts={"Unit_Price_PKR": "#,##0"},
    note={"C1": f"Source: {'LIVE onlyaura.com.pk/products.json' if LIVE_OK else 'saved snapshot'}."})

ws = wb.create_sheet("Store_Master")
write_sheet(ws, ["Store_ID","Store_Name","City","Region"], stores, [10, 26, 14, 12])

ws = wb.create_sheet("BA_Master")
write_sheet(ws, ["BA_ID","BA_Name","Store_ID","Monthly_Target_PKR","Hire_Date"],
            [[b[0], b[1], b[2], b[3], b[4]] for b in bas], [10, 20, 11, 20, 13],
            fmts={"Monthly_Target_PKR": "#,##0", "Hire_Date": "yyyy-mm-dd"})

ws = wb.create_sheet("Sales_Data")
sh = ["Transaction_ID","Date","BA_ID","Store_ID","SKU_ID","Product_Name","Category",
      "Unit_Price_PKR","Units_Sold","Total_Sales_PKR","Customer_Demos_Given"]
write_sheet(ws, sh, [[s[h] for h in sh] for s in sales],
            [15, 12, 9, 10, 10, 62, 15, 16, 12, 16, 22],
            fmts={"Date": "yyyy-mm-dd", "Unit_Price_PKR": "#,##0", "Total_Sales_PKR": "#,##0"})

wb.save(OUT)
print("[excel] Saved:", OUT)

# ----------------------------------------------------------------------------
# 9. Pre-compute dashboard payload
# ----------------------------------------------------------------------------
def make_payload():
    tgt = {b[0]: b[3] for b in bas}
    rev = defaultdict(int); units = defaultdict(int); demos = defaultdict(int); rows = defaultdict(int)
    for s in sales:
        rev[s["BA_ID"]] += s["Total_Sales_PKR"]; units[s["BA_ID"]] += s["Units_Sold"]
        demos[s["BA_ID"]] += s["Customer_Demos_Given"]; rows[s["BA_ID"]] += 1
    ba_rows = []
    for b in bas:
        i = b[0]
        ba_rows.append(dict(
            ba=i, name=b[1], store=b[2], target=tgt[i], revenue=rev[i],
            ach=round(rev[i] / tgt[i] * 100, 2), units=units[i],
            demos=demos[i], conv=round(units[i] / demos[i] * 100, 2),
            rows=rows[i]))
    cat_rev = defaultdict(int); cat_units = defaultdict(int)
    for s in sales:
        cat_rev[s["Category"]] += s["Total_Sales_PKR"]; cat_units[s["Category"]] += s["Units_Sold"]
    sub_rev = defaultdict(int)
    pm = {p["SKU_ID"]: p for p in products}
    for s in sales:
        sub_rev[pm[s["SKU_ID"]]["Sub_Category"]] += s["Total_Sales_PKR"]

    day_rev = defaultdict(int); day_units = defaultdict(int); day_rows = defaultdict(int)
    for s in sales:
        k = s["Date"].isoformat()
        day_rev[k] += s["Total_Sales_PKR"]; day_units[k] += s["Units_Sold"]; day_rows[k] += 1
    day_series = [dict(date=k, revenue=day_rev[k], units=day_units[k], rows=day_rows[k],
                       weekend=is_wkend(dt.date.fromisoformat(k)))
                  for k in sorted(day_rev)]

    wk = [s for s in sales if is_wkend(s["Date"])]
    wd = [s for s in sales if not is_wkend(s["Date"])]
    nwk = sum(is_wkend(d) for d in dates); nwd = len(dates) - nwk

    top = Counter()
    for s in sales: top[s["Product_Name"]] += s["Total_Sales_PKR"]

    return dict(
        generated=dt.datetime.now().isoformat(timespec="seconds"),
        catalog_source="LIVE onlyaura.com.pk" if LIVE_OK else "saved snapshot",
        n_products=len(products), n_sales=len(sales),
        total_revenue=sum(rev.values()), total_units=sum(units.values()),
        overall_conv=round(sum(units.values()) / sum(demos.values()) * 100, 2),
        ba=ba_rows,
        category=dict(cat_rev),
        subcategory=dict(sub_rev),
        days=day_series,
        weekend=dict(
            days=nwk, weekday_days=nwd,
            rows=round(len(wk)/nwk, 2), weekday_rows=round(len(wd)/nwd, 2),
            units=round(sum(s['Units_Sold'] for s in wk)/nwk, 2),
            weekday_units=round(sum(s['Units_Sold'] for s in wd)/nwd, 2),
            revenue=round(sum(s['Total_Sales_PKR'] for s in wk)/nwk),
            weekday_revenue=round(sum(s['Total_Sales_PKR'] for s in wd)/nwd)),
        top_products=[dict(name=k, revenue=v) for k, v in top.most_common(10)],
        products=[
            dict(sku=p["SKU_ID"], name=p["Product_Name"], cat=p["Category"],
                 sub=p["Sub_Category"], price=p["Unit_Price_PKR"],
                 stock=p["Website_Stock_Status"], url=p["Product_URL"])
            for p in products],
    )

PAYLOAD = make_payload()

# ----------------------------------------------------------------------------
# 10. HTTP server + dashboard
# ----------------------------------------------------------------------------
DASHBOARD_HTML = r"""<!DOCTYPE html>
<html lang="en"><head>
<meta charset="utf-8"><title>ONLYAURA · BA Live Dashboard</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<style>
:root{--g:#2E5A44;--bg:#f6f8f7;--card:#fff;--txt:#1d2a24;--muted:#7a8a82;}
*{box-sizing:border-box}body{margin:0;font-family:-apple-system,Segoe UI,Roboto,Arial,sans-serif;background:var(--bg);color:var(--txt)}
header{background:linear-gradient(135deg,#2E5A44,#3d7a5c);color:#fff;padding:22px 30px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px}
header h1{margin:0;font-size:22px;letter-spacing:.3px}header .meta{font-size:13px;opacity:.9}
.pill{background:rgba(255,255,255,.18);padding:6px 12px;border-radius:99px;font-size:12px;margin-left:8px}
main{padding:22px 30px;display:grid;gap:18px}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:14px}
.kpi{background:var(--card);border-radius:12px;padding:16px;box-shadow:0 1px 3px rgba(0,0,0,.05)}
.kpi h3{margin:0 0 6px;font-size:12px;color:var(--muted);font-weight:600;text-transform:uppercase;letter-spacing:.5px}
.kpi .v{font-size:24px;font-weight:700;color:var(--g)}.kpi .s{font-size:12px;color:var(--muted);margin-top:4px}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:18px}@media(max-width:900px){.grid{grid-template-columns:1fr}}
.card{background:var(--card);border-radius:12px;padding:18px;box-shadow:0 1px 3px rgba(0,0,0,.05)}
.card h2{margin:0 0 12px;font-size:15px;color:var(--g)}
.card canvas{max-height:300px}
table{width:100%;border-collapse:collapse;font-size:13px}
th,td{padding:8px 6px;text-align:left;border-bottom:1px solid #eef2f0}
th{color:var(--muted);font-size:11px;text-transform:uppercase;letter-spacing:.5px}
tr:hover td{background:#f6faf8}
.badge{display:inline-block;padding:2px 8px;border-radius:99px;font-size:11px;font-weight:600}
.b-ok{background:#e3f2e9;color:#2E5A44}.b-warn{background:#fff2d9;color:#a46a00}.b-bad{background:#fde3e0;color:#b33}
.tag{font-size:11px;color:var(--muted)}
footer{padding:14px 30px;color:var(--muted);font-size:12px;text-align:center}
</style></head><body>
<header>
  <div><h1>ONLYAURA · Brand Ambassador Live Dashboard</h1>
    <div class="meta">Updated: <span id="ts">–</span> · Catalog: <span id="src">–</span></div></div>
  <div><span class="pill">Auto-refresh 5s</span><span class="pill" id="nprod">–</span><span class="pill" id="nsales">–</span></div>
</header>
<main>
  <section class="kpis" id="kpis"></section>
  <section class="grid">
    <div class="card"><h2>Revenue vs Target by BA</h2><canvas id="cBA"></canvas></div>
    <div class="card"><h2>Revenue by Category</h2><canvas id="cCat"></canvas></div>
  </section>
  <section class="grid">
    <div class="card"><h2>Daily Revenue (weekend highlighted)</h2><canvas id="cDay"></canvas></div>
    <div class="card"><h2>Conversion % by BA</h2><canvas id="cConv"></canvas></div>
  </section>
  <section class="grid">
    <div class="card"><h2>Top 10 Products by Revenue</h2><canvas id="cTop"></canvas></div>
    <div class="card"><h2>BA Scorecard</h2><table id="tBA"><thead><tr>
      <th>BA</th><th>Name</th><th>Store</th><th>Rev</th><th>Ach</th><th>Conv</th></tr></thead><tbody></tbody></table></div>
  </section>
</main>
<footer>Dummy demo data · generated by onlyaura_generate.py · press Ctrl+C in the terminal to stop the server</footer>
<script>
const fmt = n => 'PKR ' + Math.round(n).toLocaleString();
let charts = {};
function mkChart(id, cfg){
  if(charts[id]){ charts[id].data = cfg.data; charts[id].options = cfg.options; charts[id].update('none'); return; }
  charts[id] = new Chart(document.getElementById(id), cfg);
}
function render(d){
  document.getElementById('ts').textContent = d.generated;
  document.getElementById('src').textContent = d.catalog_source;
  document.getElementById('nprod').textContent = d.n_products + ' SKUs';
  document.getElementById('nsales').textContent = d.n_sales + ' rows';

  document.getElementById('kpis').innerHTML = `
    <div class="kpi"><h3>Total Revenue</h3><div class="v">${fmt(d.total_revenue)}</div><div class="s">${d.n_sales} transactions</div></div>
    <div class="kpi"><h3>Units Sold</h3><div class="v">${d.total_units.toLocaleString()}</div><div class="s">across ${Object.keys(d.category).length} categories</div></div>
    <div class="kpi"><h3>Overall Conversion</h3><div class="v">${d.overall_conv}%</div><div class="s">demos → sales</div></div>
    <div class="kpi"><h3>Weekend vs Weekday Rev/day</h3><div class="v">${(d.weekend.revenue/d.weekend.weekday_revenue).toFixed(2)}×</div><div class="s">${fmt(d.weekend.revenue)} vs ${fmt(d.weekend.weekday_revenue)}</div></div>
    <div class="kpi"><h3>Top SKU</h3><div class="v" style="font-size:15px">${d.top_products[0]?.name || '–'}</div><div class="s">${fmt(d.top_products[0]?.revenue || 0)}</div></div>`;

  mkChart('cBA', {
    type:'bar',
    data:{ labels:d.ba.map(b=>b.ba+'\n'+b.name),
      datasets:[
        {label:'Revenue', data:d.ba.map(b=>b.revenue), backgroundColor:'#2E5A44'},
        {label:'Target',  data:d.ba.map(b=>b.target),  backgroundColor:'#c8d6cd'}]},
    options:{responsive:true,plugins:{legend:{position:'bottom'}},
      scales:{y:{ticks:{callback:v=>'PKR '+Math.round(v/1000)+'k'}}}}
  });
  mkChart('cCat', {
    type:'doughnut',
    data:{labels:Object.keys(d.category),
      datasets:[{data:Object.values(d.category),
        backgroundColor:['#2E5A44','#4d8a6b','#76b191','#a7d0ba','#cbe6d7','#e3f2e9']}]},
    options:{plugins:{legend:{position:'right'}}}
  });
  mkChart('cDay', {
    type:'line',
    data:{labels:d.days.map(x=>x.date.slice(5)),
      datasets:[{label:'Revenue', data:d.days.map(x=>x.revenue),
        borderColor:'#2E5A44', backgroundColor:'rgba(46,90,68,.15)', fill:true, tension:.3,
        pointBackgroundColor:d.days.map(x=>x.weekend?'#b33':'#2E5A44'),
        pointRadius:d.days.map(x=>x.weekend?5:3)}]},
    options:{plugins:{legend:{display:false}},
      scales:{y:{ticks:{callback:v=>'PKR '+Math.round(v/1000)+'k'}}}}
  });
  mkChart('cConv', {
    type:'bar',
    data:{labels:d.ba.map(b=>b.ba),
      datasets:[{label:'Conversion %', data:d.ba.map(b=>b.conv),
        backgroundColor:d.ba.map(b=>b.conv>=45?'#2E5A44':b.conv>=30?'#d9a52a':'#b33')}]},
    options:{plugins:{legend:{display:false}},
      scales:{y:{beginAtZero:true,ticks:{callback:v=>v+'%'},max:60}}}
  });
  mkChart('cTop', {
    type:'bar',
    data:{labels:d.top_products.map(x=>x.name.length>32?x.name.slice(0,30)+'…':x.name),
      datasets:[{label:'Revenue', data:d.top_products.map(x=>x.revenue), backgroundColor:'#4d8a6b'}]},
    options:{indexAxis:'y',plugins:{legend:{display:false}},
      scales:{x:{ticks:{callback:v=>'PKR '+Math.round(v/1000)+'k'}}}}
  });

  const tb = document.querySelector('#tBA tbody'); tb.innerHTML='';
  d.ba.forEach(b=>{
    const badge = b.ach>=100?'b-ok':b.ach>=80?'b-warn':'b-bad';
    tb.innerHTML += `<tr><td><b>${b.ba}</b></td><td>${b.name}</td><td>${b.store}</td>
      <td>${fmt(b.revenue)}</td>
      <td><span class="badge ${badge}">${b.ach.toFixed(1)}%</span></td>
      <td>${b.conv.toFixed(1)}%</td></tr>`;
  });
}
async function tick(){ try{ const r=await fetch('/api/data',{cache:'no-store'}); render(await r.json()); }catch(e){} }
tick(); setInterval(tick, 5000);
</script></body></html>"""

class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        p = urlparse(self.path).path
        if p in ("/", "/index.html"):
            body = DASHBOARD_HTML.encode("utf-8")
            self.send_response(200); self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body))); self.end_headers()
            self.wfile.write(body)
        elif p == "/api/data":
            body = json.dumps(PAYLOAD, default=str).encode("utf-8")
            self.send_response(200); self.send_header("Content-Type", "application/json")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(body))); self.end_headers()
            self.wfile.write(body)
        else:
            self.send_response(404); self.end_headers()
    def log_message(self, *a): pass

def run_server():
    addr = ("127.0.0.1", args.port)
    srv = ThreadingHTTPServer(addr, Handler)
    url = f"http://{addr[0]}:{addr[1]}/"
    print(f"[dashboard] {url}")
    print("[dashboard] Press Ctrl+C to stop.")
    if not args.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\n[dashboard] stopped.")
    finally:
        srv.server_close()

# ----------------------------------------------------------------------------
# 11. Validation printout, then serve
# ----------------------------------------------------------------------------
print("Products:", len(products), "| Sales rows:", len(sales))
print("Category counts:", dict(Counter(p["Category"] for p in products)))
tgt = {b[0]: b[3] for b in bas}
rev = defaultdict(int); units = defaultdict(int); demos = defaultdict(int); n = defaultdict(int)
for s in sales:
    rev[s["BA_ID"]] += s["Total_Sales_PKR"]; units[s["BA_ID"]] += s["Units_Sold"]
    demos[s["BA_ID"]] += s["Customer_Demos_Given"]; n[s["BA_ID"]] += 1
for b in bas:
    i = b[0]
    print(f"{i} {b[1]:13s} rows={n[i]:2d} rev={rev[i]:>8,} target={tgt[i]:>7,} "
          f"ach={rev[i]/tgt[i]:.1%} conv={units[i]/demos[i]:.1%}")
print("Total revenue:", sum(rev.values()), "| Units:", sum(units.values()),
      "| Overall conv: %.1f%%" % (100*sum(units.values())/sum(demos.values())))

assert all(s["Total_Sales_PKR"] == s["Unit_Price_PKR"] * s["Units_Sold"] for s in sales)
assert all(s["Customer_Demos_Given"] > s["Units_Sold"] for s in sales)

run_server()