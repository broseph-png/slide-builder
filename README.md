# TFT Slide Builder

Generates item build guide slides for the *How to Navigate* PowerPoint deck.
Each `.txt` protocol file produces one slide: champion splash art on the left,
labeled item rows with priority operators on the right.

---

## Setup

Requires Python 3.10+ and `python-pptx`:

```bash
pip install python-pptx
```

---

## Usage

```bash
python build_slide.py <input.txt> [--pptx <deck.pptx>] [--output <out.pptx>] [--slide <N>]
```

| Argument | Default | Description |
|---|---|---|
| `input.txt` | *(required)* | Protocol file describing the slide |
| `--pptx` | `How to Navigate 17.2b(2).pptx` in same folder as script | Source deck to append into |
| `--output` | Same as `--pptx` | Where to save the result |
| `--slide` | *(end of deck)* | Insert at this 1-based slide position instead of appending |

**Example:**

```bash
python build_slide.py kindred.txt \
  --pptx "C:\repo\barontactics-ml\How to Navigate 17.2b(2).pptx" \
  --output "C:\repo\slide-builder\output.pptx"
```

---

## Protocol Format

Create a plain `.txt` file following this structure:

```
Champion Name: <Name>

[custom]
<Item Name>: <C:\path\to\image.png or https://url>

LABEL: Item [>|=] Item [>|=] Item
LABEL: Item
```

### Line-by-line breakdown

| Line | Required | Description |
|---|---|---|
| `Champion Name: X` | Yes | Must be the first non-blank line. Exact in-game name. |
| `[custom]` block | No | Maps item names to image sources. Must come before row definitions. |
| Row lines | Yes (≥1) | `LABEL: items...` — defines one item priority row. |
| `# comment` | — | Lines starting with `#` are ignored. |

### Row syntax

```
LABEL: Item1 > Item2 = Item3 = Item4
```

- **LABEL** — Short text shown on the left (e.g. `BIS`, `AD`, `AMP/Util`). No length limit but keep it short.
- **`>`** — "Strictly better than". Rendered as a `>` between the two item images.
- **`=`** — "Equal priority / interchangeable". Rendered as `=` between the two item images.
- Items separated only by spaces are not valid — you must use `>` or `=` between every pair.
- Up to **6 items per row**. Up to **5 rows** fit cleanly; more rows compress the vertical spacing.

### Operator rendering

```
[Item A] > [Item B] = [Item C]
```
renders as three item images with `>` and `=` symbols between them, horizontally across the slide.

---

## Champions

All 63 Set 17 champions are supported. Use the in-game display name exactly:

| Cost | Champions |
|---|---|
| 1 | Aatrox, Briar, Caitlyn, Cho'Gath, Ezreal, Leona, Lissandra, Nasus, Poppy, Rek'Sai, Talon, Teemo, Twisted Fate, Veigar |
| 2 | Akali, Bel'Veth, Gnar, Gragas, Gwen, Jax, Jinx, Meepsie, Milio, Mordekaiser, Pantheon, Pyke, Zoe |
| 3 | Aurora, Diana, Fizz, Illaoi, Kai'Sa, Lulu, Maokai, Miss Fortune, Ornn, Rhaast, Samira, Urgot, Viktor |
| 4 | Aurelion Sol, Corki, Karma, Kindred, LeBlanc, Master Yi, Nami, Nunu, Rammus, Riven, Tahm Kench, The Mighty Mech, Xayah |
| 5 | Bard, Blitzcrank, Fiora, Graves, Jhin, Morgana, Shen, Sona, Vex, Zed |

Champion splash art is fetched from:
```
https://cdn.metatft.com/cdn-cgi/image/width=1024,height=512,format=auto/
  https://cdn.metatft.com/file/metatft/championsplashes/tft17_{id}.png
```

---

## Items

All standard craftable TFT items resolve automatically by name. These names with special CDN keys are handled internally:

| In-game name | CDN key used |
|---|---|
| Edge of Night | `guardianangel` |
| Protector's Vow | `frozenheart` |
| Hand of Justice | `unstableconcoction` |
| Sunfire Cape | `redbuff` |
| Striker's Flail | `powergauntlet` |
| Spirit Visage | `redemption` |
| Red Buff | `rapidfirecannon` |
| Nashor's Tooth | `leviathan` |
| Evenshroud | `spectralgauntlet` |
| Void Staff | `statikkshiv` |
| Kraken Slayer | `runaanshurricane` |

All other items: lowercase the name, strip non-alphanumeric characters, use as the CDN key.

**Full auto-resolving item list:**

Deathblade, Giant Slayer, Hextech Gunblade, Spear of Shojin, Edge of Night,
Bloodthirster, Sterak's Gage, Infinity Edge, Red Buff, Guinsoo's Rageblade,
Void Staff, Titan's Resolve, Kraken Slayer, Nashor's Tooth, Last Whisper,
Rabadon's Deathcap, Archangel's Staff, Crownguard, Ionic Spark, Morellonomicon,
Jeweled Gauntlet, Blue Buff, Protector's Vow, Adaptive Helm, Spirit Visage,
Hand of Justice, Bramble Vest, Gargoyle Stoneplate, Sunfire Cape, Dragon's Claw,
Evenshroud, Quicksilver, Striker's Flail, Thief's Gloves

---

## Custom Items

For non-standard items (new set items, augments, custom icons), add a `[custom]` block before your rows:

```
Champion Name: Jhin

[custom]
Malware Matrix: C:\repo\slide-builder\images\malware_matrix.png
Target-Lock Optics: https://example.com/target_lock.png

BIS: Infinity Edge > Malware Matrix = Deathblade
AMP: Target-Lock Optics = Last Whisper
```

- Local paths can be absolute (`C:\...`) or relative to where you run the script.
- If a custom path/URL fails, the item falls back to a gray placeholder box.
- If an item is not in `[custom]` and not in the CDN, it renders as a gray labeled placeholder automatically — the slide still generates.

---

## Slide Layout (reference)

All measurements derived from slide 11 of the source deck (Master Yi reference slide).

| Element | Position | Size |
|---|---|---|
| Title | 0.34" from left, 0.49" from top | 9.32" × 0.63" |
| Champion splash | 0.34" from left, 1.88" from top | 3.59" × 2.58" |
| Row labels | 4.14" from left | auto vertical spacing |
| First item per row | 5.08" from left | 0.67" × 0.67" |
| Item-to-item step | 1.04" | — |
| Operator symbol | between items | 0.37" wide |

Row vertical positions distribute evenly across the champion portrait height based on the number of rows defined.

---

## Example Protocol

```
Champion Name: Kindred

# Kindred item build guide
AD: Kraken Slayer > Deathblade
AS: Guinsoo's Rageblade
AMP/Util: Giant Slayer = Last Whisper = Red Buff
```

See `example.txt` for a ready-to-run file.
