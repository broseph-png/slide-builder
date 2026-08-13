#!/usr/bin/env python3
"""
build_slide.py — Generate a TFT item build guide slide in PowerPoint.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
PROTOCOL FORMAT
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Champion Name: <Champion Name>

[custom]                                  ← optional section for non-standard items
Malware Matrix: C:/path/to/image.png      ← local file path
Target-Lock Optics: https://example.com/item.png  ← or a URL

EON: Edge of Night
GS: Giant Slayer
AMP: Malware Matrix > Target-Lock Optics = Quick Silver = Hand of Justice

Rules
-----
• "Champion Name:" must be the first non-blank line.
• The optional [custom] block maps any item name to a local file path or URL.
  It must come before the row definitions.
• Each row line is: LABEL: Item1 [>|=] Item2 [>|=] Item3 ...
    - LABEL  — short abbreviation shown on the left (e.g. EON, GS, AMP)
    - >      — "strictly better than" (rendered as >)
    - =      — "equal priority"       (rendered as =)
• Item names use their in-game names. Standard craftable TFT items are auto-
  resolved to CDN images. Unknown items get a text placeholder unless you
  supply a mapping in [custom].
• Up to 6 items per row and 5 rows recommended before layout gets tight.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
USAGE
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  python build_slide.py input.txt [options]

  --pptx    Source PPTX to append into
            (default: "How to Navigate 17.2b(2).pptx" in same dir as script)
  --output  Save result here (default: overwrite --pptx)
  --slide   Insert at this 1-based position (default: append to end)

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
EXAMPLE
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Champion Name: Master Yi

EON: Edge of Night
GS: Giant Slayer
AMP: Malware Matrix > Target-Lock Optics = Quick Silver = Hand of Justice
"""

import sys
import argparse
import re
import io
import os
import urllib.request

from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ---------------------------------------------------------------------------
# Champion ID lookup  (display name → CDN id fragment)
# ---------------------------------------------------------------------------
_CHAMPION_IDS = {
    "aatrox": "aatrox", "briar": "briar", "caitlyn": "caitlyn",
    "cho'gath": "chogath", "chogath": "chogath",
    "ezreal": "ezreal", "leona": "leona", "lissandra": "lissandra",
    "nasus": "nasus", "poppy": "poppy", "rek'sai": "reksai", "reksai": "reksai",
    "talon": "talon", "teemo": "teemo", "twisted fate": "twistedfate",
    "veigar": "veigar",
    "akali": "akali", "bel'veth": "belveth", "belveth": "belveth",
    "gnar": "gnar", "gragas": "gragas", "gwen": "gwen",
    "jax": "jax", "jinx": "jinx", "meepsie": "ivernminion",
    "milio": "milio", "mordekaiser": "mordekaiser", "pantheon": "pantheon",
    "pyke": "pyke", "zoe": "zoe",
    "aurora": "aurora", "diana": "diana", "fizz": "fizz",
    "illaoi": "illaoi", "kai'sa": "kaisa", "kaisa": "kaisa",
    "lulu": "lulu", "maokai": "maokai", "miss fortune": "missfortune",
    "ornn": "ornn", "rhaast": "rhaast", "samira": "samira",
    "urgot": "urgot", "viktor": "viktor",
    "aurelion sol": "aurelionsol", "asol": "aurelionsol", "corki": "corki", "karma": "karma",
    "kindred": "kindred", "leblanc": "leblanc", "master yi": "masteryi",
    "nami": "nami", "nunu": "nunu", "rammus": "rammus",
    "riven": "riven", "tahm kench": "tahmkench",
    "the mighty mech": "galio", "mighty mech": "galio", "xayah": "xayah",
    "bard": "bard", "blitzcrank": "blitzcrank", "fiora": "fiora",
    "graves": "graves", "jhin": "jhin", "morgana": "morgana",
    "shen": "shen", "sona": "sona", "vex": "vex", "zed": "zed",
}

def get_champion_image_url(name: str) -> str:
    cid = _CHAMPION_IDS.get(name.lower().strip())
    if not cid:
        raise ValueError(f"Unknown champion: {name!r}")
    return f"https://cdn.metatft.com/cdn-cgi/image/width=1024,height=512,format=auto/https://cdn.metatft.com/file/metatft/championsplashes/tft17_{cid}.png"

# ---------------------------------------------------------------------------
# Item image URL  (mirrors getItemImageUrl from items.ts)
# ---------------------------------------------------------------------------
_ITEM_REMAP = {
    "edgeofnight":      "guardianangel",
    "protectorsvow":    "frozenheart",
    "handofjustice":    "unstableconcoction",
    "sunfirecape":      "redbuff",
    "strikersflail":    "powergauntlet",
    "spiritvisage":     "redemption",
    "redbuff":          "rapidfirecannon",
    "nashorstooth":     "leviathan",
    "evenshroud":       "spectralgauntlet",
    "voidstaff":        "statikkshiv",
    "krakenslayer":     "runaanshurricane",
    # Set 17 items & emblems
    "steadfastheart":       "nightharvester",
    "darkstaremblem":       "tft17_item_darkstaremblemitem",
    "animaemblem":          "tft17_item_animasquademblemitem",
    "brawleremblem":        "tft17_emblem_brawler",
}

_ALIASES = {
    # Attack / crit
    "ie":           "infinityedge",
    "db":           "deathblade",
    "guinsoo":      "guinsoosrageblade",
    "rageblade":    "guinsoosrageblade",
    "kraken":       "krakenslayer",
    # AP
    "rabadon":      "rabadonsdeathcap",
    "rabadons":     "rabadonsdeathcap",
    "deathcap":     "rabadonsdeathcap",
    "jg":           "jeweledgauntlet",
    "jeweled":      "jeweledgauntlet",
    "arcangel":     "archangelsstaff",
    "archangel":    "archangelsstaff",
    # Mana
    "shojin":       "spearofshojin",
    "nashor":       "nashorstooth",
    "blue":         "bluebuff",
    # Utility / amp
    "gs":           "giantslayer",
    "eon":          "edgeofnight",
    "gunblade":     "hextechgunblade",
    "morello":      "morellonomicon",
    "striker":      "strikersflail",
    "lw":           "lastwhisper",
    "qss":          "quicksilver",
    # Defense
    "titans":       "titansresolve",
    "sterak":       "steraksgage",
    "steraks":      "steraksgage",
    "gargoyle":     "gargoylestoneplate",
    "warmogs":      "warmogsarmor",
    "vow":          "protectorsvow",
    "bramble":      "bramblevest",
    "dclaw":        "dragonsclaw",
    "adaptive":     "adaptivehelm",
    "steadfast":    "steadfastheart",
    "sunfire":      "sunfirecape",
    "spirit":           "spiritvisage",
    # Emblems
    "anima":            "animaemblem",
    "animaemblem":      "animaemblem",
    "brawleremblem":    "brawleremblem",
}

def get_item_image_url(name: str) -> str:
    key = re.sub(r"[^a-z0-9]", "", name.lower())
    # Expand shorthands first, then apply CDN remaps
    key = _ALIASES.get(key, key)
    key = _ITEM_REMAP.get(key, key)

    # Keys that already include their full CDN filename prefix
    if key.startswith(("tft17_", "tft14_", "tft18_", "tft15_", "tft16_")):
        filename = key
    else:
        filename = f"tft_item_{key}"
    base = f"https://cdn.metatft.com/file/metatft/items/{filename}.png"
    return f"https://cdn.metatft.com/cdn-cgi/image/width=200,height=200,format=auto/{base}"

# ---------------------------------------------------------------------------
# Image fetching (supports URL or local path)
# ---------------------------------------------------------------------------
def fetch_image_bytes(source: str) -> bytes:
    """Fetch image from a URL or local file path."""
    if source.startswith(("http://", "https://")):
        req = urllib.request.Request(source, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            return resp.read()
    else:
        # Local file — resolve relative to CWD or as absolute
        path = os.path.abspath(source)
        with open(path, "rb") as f:
            return f.read()

# ---------------------------------------------------------------------------
# Protocol parser
# ---------------------------------------------------------------------------
def parse_block(lines: list) -> tuple:
    """Parse one champion block (list of stripped non-empty lines).
    Returns (champion_name, custom_items, rows).
    """
    champion_name = None
    custom_items: dict = {}
    rows = []
    in_custom_block = False

    for line in lines:
        stripped = line.strip()
        if not stripped or stripped.startswith("#"):
            continue

        if stripped.lower() == "[custom]":
            in_custom_block = True
            continue

        if stripped.lower().startswith("champion name:"):
            champion_name = stripped.split(":", 1)[1].strip()
            in_custom_block = False
            continue

        if in_custom_block:
            if ":" in stripped:
                item_name, source = stripped.split(":", 1)
                custom_items[item_name.strip()] = source.strip()
            continue

        if ":" in stripped:
            in_custom_block = False
            label, rest = stripped.split(":", 1)
            label = label.strip()
            rest = rest.strip()
            tokens = re.split(r'\s*(>|=)\s*', rest)
            items = []
            op = None
            for tok in tokens:
                tok = tok.strip().strip('"')
                if not tok:
                    continue
                if tok in (">", "="):
                    op = tok
                else:
                    items.append({"name": tok, "op_before": op})
                    op = None
            if items:
                rows.append({"label": label, "items": items})

    if not champion_name:
        raise ValueError("Block missing 'Champion Name:' line.")
    if not rows:
        raise ValueError(f"Block for {champion_name!r} has no item rows.")
    return champion_name, custom_items, rows


def parse_protocol(text: str) -> list:
    """
    Parse a protocol file containing one or more champion blocks separated by
    '---' or simply by a new 'Champion Name:' line.

    Returns a list of (champion_name, custom_items, rows) tuples.
    """
    # Split on explicit '---' separators first
    raw_blocks = re.split(r'^\s*---\s*$', text, flags=re.MULTILINE)

    builds = []
    for raw in raw_blocks:
        raw = raw.strip()
        if not raw:
            continue
        # A raw block may itself contain multiple champions (each starting with
        # 'Champion Name:'). Split on those lines so both formats work.
        sub_blocks = re.split(r'(?=^\s*Champion Name\s*:)', raw,
                              flags=re.MULTILINE | re.IGNORECASE)
        for sub in sub_blocks:
            sub = sub.strip()
            if not sub:
                continue
            builds.append(parse_block(sub.splitlines()))

    if not builds:
        raise ValueError("No champion blocks found in protocol file.")
    return builds

# ---------------------------------------------------------------------------
# Layout constants  (pixel-perfect from slide 11)
# ---------------------------------------------------------------------------
SLIDE_W = 9144000
SLIDE_H = 5143500

# Title
TITLE_L = 311700
TITLE_T = 444425
TITLE_W = 8520600
TITLE_H = 572700
TITLE_SIZE = Pt(28)

# Champion portrait
PORT_L = 311700
PORT_T = 1722763
PORT_W = 3282701
PORT_H = 2361676

# Row labels (left column)
LABEL_L = 3786463
LABEL_W = 910200
LABEL_H = 345900
LABEL_SIZE = Pt(12)

# Item images
ITEM_X0   = 4647225   # x of first item in every row
ITEM_SZ   = 609600    # square item image (≈0.667")
ITEM_STEP = 951200    # left-to-left spacing between consecutive items

# Operators
OP_DX   = 611113      # item_left → op_left offset
OP_W    = 340500
OP_H    = 535200
OP_SIZE = Pt(22)
OP_DY   = 37200       # op_top below item_top

# Placeholder text for unknown items
PLACEHOLDER_SIZE = Pt(7)

WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GRAY  = RGBColor(0x88, 0x88, 0x88)

# ---------------------------------------------------------------------------
# Row y-position calculation
# ---------------------------------------------------------------------------
def row_item_tops(n_rows: int) -> list:
    if n_rows == 1:
        return [PORT_T + PORT_H // 2 - ITEM_SZ // 2]
    usable = PORT_H - ITEM_SZ
    step = usable // (n_rows - 1)
    return [PORT_T + i * step for i in range(n_rows)]

def row_label_top(item_top: int) -> int:
    return item_top + 131850   # measured constant offset

# ---------------------------------------------------------------------------
# Shape helpers
# ---------------------------------------------------------------------------
def add_textbox(slide, left, top, width, height, text,
                font_size, color=WHITE, bold=False, align=PP_ALIGN.LEFT):
    txBox = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(width), Emu(height))
    tf = txBox.text_frame
    tf.word_wrap = False
    para = tf.paragraphs[0]
    para.alignment = align
    run = para.add_run()
    run.text = text
    run.font.size = font_size
    run.font.bold = bold
    run.font.color.rgb = color
    return txBox

def add_picture_bytes(slide, img_bytes, left, top, width, height):
    return slide.shapes.add_picture(
        io.BytesIO(img_bytes), Emu(left), Emu(top), Emu(width), Emu(height)
    )

def add_placeholder_box(slide, item_name, left, top, size):
    """Gray bordered box with abbreviated item name — used when image is unavailable."""
    from pptx.oxml.ns import qn
    from pptx.dml.color import RGBColor as RGB
    import lxml.etree as etree

    txBox = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(size), Emu(size))
    tf = txBox.text_frame
    tf.word_wrap = True
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    # Abbreviate long names to fit
    short = item_name if len(item_name) <= 12 else item_name[:11] + "…"
    run.text = short
    run.font.size = PLACEHOLDER_SIZE
    run.font.color.rgb = GRAY

    # Add a visible border via XML
    sp = txBox._element
    spPr = sp.find(qn("p:spPr"))
    ln_el = etree.SubElement(spPr, qn("a:ln"), w="12700")
    solidFill = etree.SubElement(ln_el, qn("a:solidFill"))
    srgbClr = etree.SubElement(solidFill, qn("a:srgbClr"), val="666666")

    return txBox

# ---------------------------------------------------------------------------
# Core slide builder
# ---------------------------------------------------------------------------
def build_slide(prs: Presentation, champion_name: str,
                custom_items: dict, rows: list, insert_at: int = None):

    template_slide = prs.slides[10]   # slide 11 as layout reference
    layout = template_slide.slide_layout
    new_slide = prs.slides.add_slide(layout)

    # Optionally reposition in the deck
    if insert_at is not None:
        sldIdLst = prs.slides._sldIdLst
        entry = sldIdLst[-1]
        sldIdLst.remove(entry)
        sldIdLst.insert(insert_at - 1, entry)

    # Strip placeholders inherited from layout
    sp_tree = new_slide.shapes._spTree
    for sp in list(sp_tree)[2:]:
        sp_tree.remove(sp)

    # ── Title ────────────────────────────────────────────────────────────────
    add_textbox(new_slide, TITLE_L, TITLE_T, TITLE_W, TITLE_H,
                champion_name, TITLE_SIZE)

    # ── Champion portrait ─────────────────────────────────────────────────────
    try:
        url = get_champion_image_url(champion_name)
        img = fetch_image_bytes(url)
        add_picture_bytes(new_slide, img, PORT_L, PORT_T, PORT_W, PORT_H)
        print(f"  ✓ Champion: {champion_name}")
    except Exception as e:
        print(f"  ✗ Champion image failed: {e}")

    # ── Item rows ─────────────────────────────────────────────────────────────
    item_tops = row_item_tops(len(rows))

    for row, item_y in zip(rows, item_tops):
        label_y = row_label_top(item_y)
        add_textbox(new_slide, LABEL_L, label_y, LABEL_W, LABEL_H,
                    row["label"], LABEL_SIZE)

        for ii, entry in enumerate(row["items"]):
            item_x = ITEM_X0 + ii * ITEM_STEP

            # Operator (between this and previous item)
            if entry["op_before"]:
                op_x = item_x - ITEM_STEP + OP_DX
                add_textbox(new_slide, op_x, item_y + OP_DY, OP_W, OP_H,
                            entry["op_before"], OP_SIZE, align=PP_ALIGN.CENTER)

            # Resolve image source
            item_name = entry["name"]
            img_source = custom_items.get(item_name)   # user override first
            if img_source:
                try:
                    img = fetch_image_bytes(img_source)
                    add_picture_bytes(new_slide, img, item_x, item_y, ITEM_SZ, ITEM_SZ)
                    print(f"  ✓ Item (custom): {item_name}")
                    continue
                except Exception as e:
                    print(f"  ✗ Custom image failed for {item_name!r}: {e}")

            # Try CDN auto-resolution
            try:
                url = get_item_image_url(item_name)
                img = fetch_image_bytes(url)
                add_picture_bytes(new_slide, img, item_x, item_y, ITEM_SZ, ITEM_SZ)
                print(f"  ✓ Item: {item_name}")
            except Exception:
                # Fall back to labeled placeholder
                add_placeholder_box(new_slide, item_name, item_x, item_y, ITEM_SZ)
                print(f"  ⚠ Placeholder: {item_name} (not found in CDN)")

    return new_slide

# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_PPTX = os.path.join(SCRIPT_DIR, "How to Navigate 17.2b(2).pptx")

def main():
    parser = argparse.ArgumentParser(
        description="Generate a TFT item build guide slide.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("input",
                        help="Protocol text file (or '-' for stdin)")
    parser.add_argument("--pptx", default=DEFAULT_PPTX,
                        help=f"Source PPTX (default: {DEFAULT_PPTX})")
    parser.add_argument("--output", default=None,
                        help="Output PPTX path (default: overwrite --pptx)")
    parser.add_argument("--slide", type=int, default=None,
                        help="Insert at 1-based position (default: append)")
    args = parser.parse_args()

    text = sys.stdin.read() if args.input == "-" else open(args.input).read()

    builds = parse_protocol(text)
    print(f"\n{len(builds)} champion build(s) found.\n")

    prs = Presentation(args.pptx)

    for i, (champion_name, custom_items, rows) in enumerate(builds, 1):
        print(f"[{i}/{len(builds)}] {champion_name}  —  rows: {[r['label'] for r in rows]}")
        if custom_items:
            print(f"  Custom overrides: {list(custom_items.keys())}")
        build_slide(prs, champion_name, custom_items, rows,
                    insert_at=args.slide + i - 1 if args.slide else None)
        print()

    out = args.output or args.pptx
    prs.save(out)
    print(f"Saved → {out}  ({len(prs.slides)} slides total)")

if __name__ == "__main__":
    main()
