"""
FaleriaTools content editor.

A desktop app (Python 3 standard library only: tkinter) with two tabs:

  My books        the custom books in `homebrew/` (created with the source manager, `faleria_manager.py`):
                  new / import (paste JSON or load a .json file) / duplicate / delete / edit spells, items, creatures, ...
  Official books  the official content in `data/` (never changed): browse it, hide any part of it on the site, or
                  edit an entry and save it as your own version in one of your books (the original is then hidden).

  - Forms with dropdowns for the common types (spells, items, creatures); a simple form for the rest.
  - A JSON tab for every entry, for anything the forms don't cover.
  - Hide / show on the site: a whole book, a section of a book (e.g. its spells), or single entries. This is stored
    in `faleria-config.json` ("disabledSources" and "disabledEntries"); `js/faleria.js` applies it on the site.

Run it:  double-click tools/faleria-content.bat, or:  python tools/faleria_content.py
Changes are written to homebrew/<ID>.json and faleria-config.json; they only reach the live site once committed and pushed.

Forms never lose data: fields they can't show (unusual formats, extra keys) are kept exactly as they are,
and marked "(custom, see JSON)" so they can be edited in the JSON tab.
"""

import copy
import json
import re
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from tkinter import font as tkfont

import faleria_copy as fcp
from faleria_manager import BREW_DIR, BREW_INDEX_PATH, CONFIG_PATH, CORE_SOURCES, REPO, load_official_sources, read_json, write_json

# region Constants

CUSTOM = object()  # "keep the original value": the form can't represent it
CUSTOM_LABEL = "(custom, see JSON)"

ABILITIES = ["str", "dex", "con", "int", "wis", "cha"]
ABILITY_FULL = ["strength", "dexterity", "constitution", "intelligence", "wisdom", "charisma"]
DAMAGE_TYPES = ["acid", "bludgeoning", "cold", "fire", "force", "lightning", "necrotic", "piercing", "poison", "psychic", "radiant", "slashing", "thunder"]
DAMAGE_CODES = [("B", "Bludgeoning"), ("P", "Piercing"), ("S", "Slashing"), ("A", "Acid"), ("C", "Cold"), ("F", "Fire"), ("O", "Force"),
                ("L", "Lightning"), ("N", "Necrotic"), ("I", "Poison"), ("Y", "Psychic"), ("R", "Radiant"), ("T", "Thunder")]

SPELL_LEVELS = [(0, "Cantrip")] + [(i, f"{i}{'st' if i == 1 else 'nd' if i == 2 else 'rd' if i == 3 else 'th'} level") for i in range(1, 10)]
SPELL_SCHOOLS = [("A", "Abjuration"), ("C", "Conjuration"), ("D", "Divination"), ("E", "Enchantment"), ("V", "Evocation"),
                 ("I", "Illusion"), ("N", "Necromancy"), ("T", "Transmutation")]
SPELL_TIME_UNITS = [("action", "Action"), ("bonus", "Bonus action"), ("reaction", "Reaction"), ("minute", "Minute(s)"), ("hour", "Hour(s)")]
SPELL_RANGE_POINT = ["self", "touch", "sight", "unlimited"]
SPELL_RANGE_AREA = ["radius", "sphere", "cone", "line", "cube", "hemisphere"]
SPELL_RANGES = [("self", "Self"), ("touch", "Touch"), ("feet", "Feet"), ("miles", "Miles"), ("sight", "Sight"), ("unlimited", "Unlimited"),
                ("special", "Special")] + [(a, f"Self ({a})") for a in SPELL_RANGE_AREA]
SPELL_DURATION_TIMED = ["round", "minute", "hour", "day", "week", "year"]
SPELL_DURATIONS = [("instant", "Instantaneous")] + [(u, f"{u.title()}s") for u in SPELL_DURATION_TIMED] + [("permanent", "Until dispelled"), ("special", "Special")]
SPELL_CLASSES = [("Artificer", "TCE"), ("Bard", "PHB"), ("Cleric", "PHB"), ("Druid", "PHB"), ("Paladin", "PHB"), ("Ranger", "PHB"),
                 ("Sorcerer", "PHB"), ("Warlock", "PHB"), ("Wizard", "PHB")]

ITEM_CATEGORIES = [("wondrous", "Wondrous item"), ("M", "Melee weapon"), ("R", "Ranged weapon"), ("LA", "Light armor"), ("MA", "Medium armor"),
                   ("HA", "Heavy armor"), ("S", "Shield"), ("P", "Potion"), ("RG", "Ring"), ("RD", "Rod"), ("WD", "Wand"), ("SC", "Scroll"),
                   ("SCF", "Spellcasting focus"), ("A", "Ammunition"), ("G", "Adventuring gear"), ("T", "Tool"), ("AT", "Artisan's tools"),
                   ("INS", "Instrument"), ("GS", "Gaming set"), ("FD", "Food and drink"), ("TG", "Trade good"), ("$", "Treasure"), ("OTH", "Other"),
                   ("", "No type")]
ITEM_WEAPONS = {"M", "R"}
ITEM_ARMORS = {"LA", "MA", "HA", "S"}
ITEM_RARITIES = [(r, r.title() if r != "none" else "None (mundane)") for r in
                 ["none", "common", "uncommon", "rare", "very rare", "legendary", "artifact", "varies", "unknown", "unknown (magic)", "other"]]
ITEM_ATTUNE = [("no", "No"), ("yes", "Yes"), ("by", "Yes, by...")]
ITEM_WEAPON_CATEGORIES = [("", "-"), ("simple", "Simple"), ("martial", "Martial")]
ITEM_PROPERTIES = [("L", "Light"), ("F", "Finesse"), ("T", "Thrown"), ("V", "Versatile"), ("2H", "Two-handed"), ("H", "Heavy"), ("R", "Reach"),
                   ("A", "Ammunition"), ("LD", "Loading"), ("S", "Special")]

SIZES = [("T", "Tiny"), ("S", "Small"), ("M", "Medium"), ("L", "Large"), ("H", "Huge"), ("G", "Gargantuan")]
CREATURE_TYPES = [(t, t.title()) for t in ["aberration", "beast", "celestial", "construct", "dragon", "elemental", "fey", "fiend", "giant",
                                           "humanoid", "monstrosity", "ooze", "plant", "undead"]]
ALIGNMENTS = [(["L", "G"], "Lawful good"), (["N", "G"], "Neutral good"), (["C", "G"], "Chaotic good"), (["L", "N"], "Lawful neutral"),
              (["N"], "Neutral"), (["C", "N"], "Chaotic neutral"), (["L", "E"], "Lawful evil"), (["N", "E"], "Neutral evil"),
              (["C", "E"], "Chaotic evil"), (["U"], "Unaligned"), (["A"], "Any alignment")]
CRS = [(c, c) for c in ["0", "1/8", "1/4", "1/2"] + [str(i) for i in range(1, 31)]]
NO_CR = (None, "None")  # summoned creatures (Wildfire Spirit, Beast Master companions, ...) have no CR
ENVIRONMENTS = [(e, e.title()) for e in ["arctic", "coastal", "desert", "forest", "grassland", "hill", "mountain", "swamp", "underdark",
                                          "underwater", "urban", "any"]]
PLANAR = "planar, "  # other environments are planes: "planar, feywild"
SPEEDS = ["walk", "fly", "swim", "climb", "burrow"]
MONSTER_SECTIONS = [("trait", "Traits"), ("action", "Actions"), ("bonus", "Bonus actions"), ("reaction", "Reactions"), ("legendary", "Legendary actions")]

# Keys that only make sense for official content (page numbers, art, reprints, ...). Dropped when importing into a book.
IMPORT_DROP_KEYS = ["page", "srd", "basicRules", "otherSources", "additionalSources", "referenceSources", "reprintedAs", "isReprinted",
                    "hasToken", "hasFluff", "hasFluffImages", "soundClip", "altArt", "tokenUrl", "foundryTokenScale"]



def drop_official_keys(ent):
    """Remove IMPORT_DROP_KEYS from an entity copied out of an official book. Call before changing its source.
    A creature with an official token keeps it, through a "token" reference to the original (its own name has no token)."""
    if ent.get("hasToken") and not ent.get("token") and not ent.get("tokenUrl") and ent.get("name") and ent.get("source"):
        ent["token"] = {"name": ent["name"], "source": ent["source"]}
    for key in IMPORT_DROP_KEYS:
        ent.pop(key, None)
    return ent


SNIPPETS = [
    ("Dice roll", "{@dice 1d6}"),
    ("Damage roll", "{@damage 2d6}"),
    ("Scaling damage (spell)", "{@scaledamage 2d6|1-9|1d6}"),
    ("Saving throw DC", "{@dc 13}"),
    ("Melee attack", "{@atk mw} {@hit 4} to hit, reach 5 ft., one target. {@h}5 ({@damage 1d6 + 2}) slashing damage."),
    ("Ranged attack", "{@atk rw} {@hit 4} to hit, range 80/320 ft., one target. {@h}5 ({@damage 1d6 + 2}) piercing damage."),
    (None, None),
    ("Link: condition", "{@condition poisoned}"),
    ("Link: spell", "{@spell fireball}"),
    ("Link: item", "{@item longsword}"),
    ("Link: creature", "{@creature goblin}"),
    ("Link: from this book", "{@spell Name|SOURCE}"),
    (None, None),
    ("Bold", "{@b text}"),
    ("Italic", "{@i text}"),
    ("Bullet list", "\n- First item\n- Second item\n"),
    ("Heading", "\n## Heading\n"),
]

# endregion


# region Entries <-> text

def _is_plain_str(s):
    return isinstance(s, str) and s and s == s.strip() and "\n" not in s and not s.startswith(("- ", "## ", "!["))


IMAGE_LINE = re.compile(r"^!\[([^\]\n]*)\]\(([^()\s]+)\)$")


def image_entry(url, title=""):
    ent = {"type": "image", "href": {"type": "external", "url": url}}
    if title:
        ent["title"] = title
    return ent


def image_to_line(e):
    """`![caption](url)` for a simple picture entry (a web link or a file in homebrew/images), else None."""
    if not (isinstance(e, dict) and e.get("type") == "image" and set(e) <= {"type", "href", "title"}):
        return None
    href, title = e.get("href"), e.get("title", "")
    if not (isinstance(href, dict) and set(href) == {"type", "url"} and href["type"] == "external" and isinstance(href["url"], str)):
        return None
    if not isinstance(title, str) or ("title" in e and not title):
        return None
    line = f"![{title}]({href['url']})"
    return line if IMAGE_LINE.match(line) else None


def _is_simple_list(e):
    return (isinstance(e, dict) and set(e) == {"type", "items"} and e["type"] == "list"
            and isinstance(e["items"], list) and e["items"] and all(_is_plain_str(i) for i in e["items"]))


def entries_to_text(entries):
    """
    Show "entries" as plain text. Returns None if they use anything beyond the simple text format:
      paragraphs separated by a blank line;  "- item" lines for a bullet list;  "## Name" for a named section.
    """
    if entries is None:
        return ""
    if not isinstance(entries, list):
        return None
    blocks = []
    in_section = False
    for e in entries:
        if _is_plain_str(e) and not in_section:
            blocks.append(e)
        elif _is_simple_list(e) and not in_section:
            blocks.append("\n".join(f"- {i}" for i in e["items"]))
        elif image_to_line(e) and not in_section:
            blocks.append(image_to_line(e))
        elif (isinstance(e, dict) and set(e) == {"type", "name", "entries"} and e["type"] == "entries"
              and _is_plain_str(e["name"]) and isinstance(e["entries"], list)):
            blocks.append(f"## {e['name']}")
            for sub in e["entries"]:
                if _is_plain_str(sub):
                    blocks.append(sub)
                elif _is_simple_list(sub):
                    blocks.append("\n".join(f"- {i}" for i in sub["items"]))
                elif image_to_line(sub):
                    blocks.append(image_to_line(sub))
                else:
                    return None
            in_section = True
        else:
            return None
    return "\n\n".join(blocks)


def text_to_entries(text):
    out = []
    section = None
    for block in re.split(r"\n[ \t]*\n", text.strip()):
        lines = [ln.strip() for ln in block.splitlines() if ln.strip()]
        if not lines:
            continue
        if lines[0].startswith("## "):
            section = {"type": "entries", "name": lines[0][3:].strip(), "entries": []}
            out.append(section)
            lines = lines[1:]
            if not lines:
                continue
        target = section["entries"] if section else out
        if len(lines) == 1 and (m := IMAGE_LINE.match(lines[0])):
            target.append(image_entry(m.group(2), m.group(1)))
        elif lines[0].startswith("- "):
            items = []
            for ln in lines:
                if ln.startswith("- "):
                    items.append(ln[2:].strip())
                else:
                    items[-1] += " " + ln
            target.append({"type": "list", "items": items})
        else:
            target.append(" ".join(lines))
    return out

# endregion


# region Small helpers

class FormError(Exception):
    """A user-facing validation message."""


def fmt_num(n):
    if isinstance(n, bool) or n is None:
        return ""
    if isinstance(n, float) and n.is_integer():
        return str(int(n))
    return str(n)


def parse_num(text, label, required=False, integer=False):
    text = (text or "").strip()
    if not text:
        if required:
            raise FormError(f"\"{label}\" is required.")
        return None
    try:
        return int(text)
    except ValueError:
        pass
    if not integer:
        try:
            return float(text)
        except ValueError:
            pass
    raise FormError(f"\"{label}\" must be a {'whole ' if integer else ''}number (got \"{text}\").")


def set_or_pop(d, key, val):
    if val is None or val == "" or val == [] or val == {}:
        d.pop(key, None)
    else:
        d[key] = val


def comma_list_to_text(lst):
    """Show a list of plain strings as "a, b, c". None if it can't be shown that way."""
    if lst is None:
        return ""
    if not isinstance(lst, list) or not all(isinstance(x, str) and x and "," not in x and x == x.strip() for x in lst):
        return None
    return ", ".join(lst)


def text_to_comma_list(text):
    return [x.strip() for x in text.split(",") if x.strip()]


def merge_checked(orig, options, checked):
    """New list for a set of checkboxes. Keeps the original list (and order) if the checked set didn't change."""
    orig = orig if isinstance(orig, list) else []
    if {x for x in orig if x in options} == set(checked):
        return orig
    return [x for x in orig if x not in options] + [o for o in options if o in checked]

# endregion


# region Widgets

class Field(ttk.Entry):
    """Single-line text field that can be put in a read-only "custom" state."""

    def __init__(self, master, width=10, **kw):
        self.var = tk.StringVar()
        super().__init__(master, textvariable=self.var, width=width, **kw)
        self.custom = False

    def set_text(self, text):
        self.custom = False
        self.state(["!disabled"])
        self.var.set("" if text is None else str(text))

    def set_custom(self):
        self.custom = True
        self.var.set(CUSTOM_LABEL)
        self.state(["disabled"])

    def get_text(self):
        return CUSTOM if self.custom else self.var.get().strip()

    def set_enabled(self, enabled):
        if not self.custom:
            self.state(["!disabled"] if enabled else ["disabled"])


class Choice(ttk.Combobox):
    """Read-only dropdown over (value, label) pairs. Unknown values show as "(custom, see JSON)" and are kept."""

    def __init__(self, master, options, width=None, on_change=None):
        self.options = list(options)
        self.labels = [label for _, label in self.options]
        width = width or max(len(label) for label in self.labels) + 2
        super().__init__(master, values=self.labels, state="readonly", width=width)
        self._on_change = on_change
        self.bind("<<ComboboxSelected>>", self._changed)

    def _changed(self, _=None):
        if self.get() != CUSTOM_LABEL:
            self.configure(values=self.labels)
        if self._on_change:
            self._on_change()

    def set_value(self, value):
        for v, label in self.options:
            if v == value and type(v) is type(value):
                self.configure(values=self.labels)
                self.set(label)
                return True
        self.set_custom()
        return False

    def set_custom(self):
        self.configure(values=[CUSTOM_LABEL] + self.labels)
        self.set(CUSTOM_LABEL)

    def set_options(self, options, keep=True):
        """Replace the options; keeps the selected value if it is still there, else selects the first option."""
        current = self.get_value() if keep else CUSTOM
        self.options = list(options)
        self.labels = [label for _, label in self.options]
        self.configure(values=self.labels)
        if current is CUSTOM or not any(v == current and type(v) is type(current) for v, _ in self.options):
            current = self.options[0][0] if self.options else None
        if self.options:
            self.set_value(current)
        else:
            self.set("")

    def get_value(self):
        label = self.get()
        for v, lab in self.options:
            if lab == label:
                return v
        return CUSTOM


class EntriesField(ttk.Frame):
    """Multi-line text for an "entries" array, with an "Insert" menu of 5etools tags."""

    HINT = "Blank line = new paragraph   ·   \"- \" = bullet   ·   \"## \" = heading   ·   ![caption](picture) = picture"

    def __init__(self, master, height=8, hint=True):
        super().__init__(master)
        self.custom = False
        bar = ttk.Frame(self)
        bar.pack(fill="x")
        if hint:
            ttk.Label(bar, text=self.HINT, style="Hint.TLabel").pack(side="left")
        btn = ttk.Menubutton(bar, text="Insert")
        menu = tk.Menu(btn, tearoff=False)
        menu.add_command(label="Picture from a file...", command=lambda: self._insert_picture(ask_picture_file(self)))
        menu.add_command(label="Picture from a web link...", command=lambda: self._insert_picture(ask_picture_link(self)))
        menu.add_separator()
        for label, snippet in SNIPPETS:
            if label is None:
                menu.add_separator()
            else:
                menu.add_command(label=label, command=lambda s=snippet: self.insert(s))
        btn["menu"] = menu
        btn.pack(side="right")
        self.btn_insert = btn

        box = ttk.Frame(self)
        box.pack(fill="both", expand=True, pady=(2, 0))
        self.text = tk.Text(box, height=height, wrap="word", undo=True, relief="solid", borderwidth=1,
                            padx=6, pady=4, font="TkTextFont", highlightthickness=0)
        scroll = ttk.Scrollbar(box, orient="vertical", command=self.text.yview)
        self.text.configure(yscrollcommand=scroll.set)
        self.text.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

    def _insert_picture(self, url):
        if url:
            self.insert(f"\n\n![]({url})\n\n")

    def insert(self, snippet):
        if not self.custom:
            self.text.insert("insert", snippet)
            self.text.focus_set()

    def set_entries(self, entries):
        text = entries_to_text(entries)
        self.text.configure(state="normal", foreground="black")
        self.text.delete("1.0", "end")
        if text is None:
            self.custom = True
            self.text.insert("1.0", "This uses advanced formatting (tables, nested blocks, ...). Edit it in the JSON tab.")
            self.text.configure(state="disabled", foreground="#888888")
            self.btn_insert.state(["disabled"])
        else:
            self.custom = False
            self.text.insert("1.0", text)
            self.text.edit_reset()
            self.btn_insert.state(["!disabled"])

    def set_custom(self):
        self.set_entries(CUSTOM)

    def get_entries(self):
        if self.custom:
            return CUSTOM
        return text_to_entries(self.text.get("1.0", "end"))


PICTURE_TYPES = [("Pictures", "*.png *.jpg *.jpeg *.webp *.gif *.svg"), ("All files", "*.*")]
PICTURE_DIR_URL = "homebrew/images"  # pictures are copied to homebrew/images/ (a folder named "img" would be gitignored)


def copy_picture(src_path):
    """Copy a picture into homebrew/images/ and return the URL the site uses for it. Same file twice -> same copy."""
    src = Path(src_path)
    folder = BREW_DIR / "images"
    folder.mkdir(parents=True, exist_ok=True)
    stem = re.sub(r"[^A-Za-z0-9_-]+", "-", src.stem).strip("-").lower() or "picture"
    ext = src.suffix.lower()
    data = src.read_bytes()
    name, i = f"{stem}{ext}", 2
    while (folder / name).exists() and (folder / name).read_bytes() != data:
        name, i = f"{stem}-{i}{ext}", i + 1
    if not (folder / name).exists():
        (folder / name).write_bytes(data)
    return f"{PICTURE_DIR_URL}/{name}"


def ask_picture_file(parent):
    path = filedialog.askopenfilename(parent=parent, title="Choose a picture", filetypes=PICTURE_TYPES)
    if not path:
        return None
    try:
        return copy_picture(path)
    except OSError as ex:
        messagebox.showerror("Can't use this picture", str(ex), parent=parent)
        return None


def ask_picture_link(parent):
    url = simpledialog.askstring("Picture from a web link", "Web address of the picture (https://...):", parent=parent)
    url = (url or "").strip()
    if not url:
        return None
    if not re.match(r"^https?://\S+$", url) or "(" in url or ")" in url:
        messagebox.showerror("Not a web link", "Use a full web address starting with https://, without spaces or brackets.", parent=parent)
        return None
    return url


class FluffEditor(ttk.Frame):
    """The "Info" and "Images" tabs of an entry on the site: `fluff: {entries, images}` stored on the entry itself."""

    def __init__(self, master):
        super().__init__(master)
        self.custom = False
        self.images = []
        g = Grid(self)
        g.section("Info", "Shown in the entry's \"Info\" tab on the site: lore, appearance, history, ...")
        self.e_info = g.full(EntriesField(self, height=12))
        g.section("Pictures", "Shown in the entry's \"Images\" tab on the site. Pictures from your computer are copied into homebrew/images/.")
        box = ttk.Frame(self)
        box.grid(row=g.r, column=0, columnspan=2, sticky="nsew", pady=4)
        g.r += 1
        self.lb = tk.Listbox(box, height=6, activestyle="none", relief="solid", borderwidth=1, highlightthickness=0, exportselection=False)
        self.lb.pack(side="left", fill="both", expand=True)
        btns = ttk.Frame(box)
        btns.pack(side="left", fill="y", padx=(8, 0))
        self.buttons = []
        for text, cmd in (("Add from a file...", lambda: self._add(ask_picture_file(self))),
                          ("Add a web link...", lambda: self._add(ask_picture_link(self))),
                          ("Caption...", self._caption), ("Move up", lambda: self._move(-1)), ("Move down", lambda: self._move(1)),
                          ("Remove", self._remove)):
            b = ttk.Button(btns, text=text, command=cmd)
            b.pack(fill="x", pady=1)
            self.buttons.append(b)
        self.l_custom = ttk.Label(self, text="", style="Hint.TLabel")
        self.l_custom.grid(row=g.r, column=0, columnspan=2, sticky="w")

    # --- pictures list ---

    @staticmethod
    def _label(img):
        href = img.get("href") if isinstance(img, dict) else None
        where = (href or {}).get("url") or (href or {}).get("path") or "(picture)"
        title = img.get("title") if isinstance(img, dict) else None
        return f"{title}  -  {where}" if title else where

    def _refresh(self, select=None):
        self.lb.delete(0, "end")
        for img in self.images:
            self.lb.insert("end", self._label(img))
        if select is not None and self.images:
            self.lb.selection_set(max(0, min(select, len(self.images) - 1)))

    def _sel(self):
        sel = self.lb.curselection()
        return sel[0] if sel else None

    def _add(self, url):
        if url and not self.custom:
            self.images.append(image_entry(url))
            self._refresh(len(self.images) - 1)

    def _caption(self):
        i = self._sel()
        if i is None or self.custom or not isinstance(self.images[i], dict):
            return
        title = simpledialog.askstring("Caption", "Caption shown under the picture (leave empty for none):",
                                       initialvalue=self.images[i].get("title", ""), parent=self)
        if title is None:
            return
        if title.strip():
            self.images[i]["title"] = title.strip()
        else:
            self.images[i].pop("title", None)
        self._refresh(i)

    def _move(self, delta):
        i = self._sel()
        if i is None or self.custom or not 0 <= i + delta < len(self.images):
            return
        self.images[i], self.images[i + delta] = self.images[i + delta], self.images[i]
        self._refresh(i + delta)

    def _remove(self):
        i = self._sel()
        if i is not None and not self.custom:
            del self.images[i]
            self._refresh(i)

    # --- load / dump ---

    def load(self, fluff):
        ok = fluff is None or (isinstance(fluff, dict) and set(fluff) <= {"entries", "images"}
                               and isinstance(fluff.get("images", []), list))
        self.custom = not ok
        self.images = copy.deepcopy((fluff or {}).get("images", [])) if ok else []
        if ok:
            self.e_info.set_entries((fluff or {}).get("entries"))
        else:
            self.e_info.set_custom()
        for b in self.buttons:
            b.state(["disabled"] if self.custom else ["!disabled"])
        self.l_custom.configure(text="This entry's info uses advanced options. Edit it in the JSON tab (\"fluff\")." if self.custom else "")
        self._refresh()

    def dump_into(self, out):
        if self.custom:
            return
        fluff = {}
        entries = self.e_info.get_entries()
        if entries is CUSTOM:
            entries = (out.get("fluff") or {}).get("entries")
        if entries:
            fluff["entries"] = entries
        if self.images:
            fluff["images"] = copy.deepcopy(self.images)
        set_or_pop(out, "fluff", fluff or None)


class ScrollFrame(ttk.Frame):
    """A vertically scrolling frame; put widgets in `.inner`. Mouse wheel is routed here by the App."""

    def __init__(self, master, padding=(16, 12)):
        super().__init__(master)
        bg = ttk.Style().lookup("TFrame", "background") or "#f0f0f0"
        self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0, background=bg)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas, padding=padding)
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.vsb.pack(side="right", fill="y")
        self.inner.bind("<Configure>", lambda _: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self._win, width=e.width))

    def scroll(self, delta):
        if self.inner.winfo_reqheight() > self.canvas.winfo_height():
            self.canvas.yview_scroll(int(-delta / 120) or (-1 if delta > 0 else 1), "units")


class Grid:
    """Label / widget rows on a two-column grid."""

    def __init__(self, parent):
        self.p = parent
        self.r = 0
        parent.columnconfigure(1, weight=1)

    def row(self, label, widget, sticky="w"):
        ttk.Label(self.p, text=label).grid(row=self.r, column=0, sticky="w", padx=(0, 14), pady=4)
        widget.grid(row=self.r, column=1, sticky=sticky, pady=4)
        self.r += 1
        return widget

    def section(self, title, hint=None):
        ttk.Label(self.p, text=title, style="Section.TLabel").grid(row=self.r, column=0, columnspan=2, sticky="w", pady=(16, 2))
        self.r += 1
        if hint:
            ttk.Label(self.p, text=hint, style="Hint.TLabel").grid(row=self.r, column=0, columnspan=2, sticky="w", pady=(0, 4))
            self.r += 1

    def full(self, widget):
        widget.grid(row=self.r, column=0, columnspan=2, sticky="nsew", pady=4)
        self.r += 1
        return widget

    def line(self):
        return ttk.Frame(self.p)


def pack_label(parent, text, padx=(14, 6)):
    ttk.Label(parent, text=text).pack(side="left", padx=padx)


def check_grid(parent, options, columns):
    """Checkbuttons on a grid; returns {value: BooleanVar}."""
    frame = ttk.Frame(parent)
    out = {}
    for i, (value, label) in enumerate(options):
        var = tk.BooleanVar()
        ttk.Checkbutton(frame, text=label, variable=var).grid(row=i // columns, column=i % columns, sticky="w", padx=(0, 14), pady=1)
        out[value] = var
    return frame, out

# endregion


# region Forms

class FormBase:
    """A form edits a copy of the original entity: keys it doesn't know (or can't show) are kept as they are."""

    TAB_TITLES = ("Details",)

    def __init__(self, notebook):
        self.frames = [ScrollFrame(notebook) for _ in self.TAB_TITLES]
        self.tabs = list(zip(self.TAB_TITLES, self.frames))
        self.orig = {}
        self._build()
        # Every type gets the site's "Info" and "Images" tabs
        frame_fluff = ScrollFrame(notebook)
        self.fluff = FluffEditor(frame_fluff.inner)
        self.fluff.pack(fill="both", expand=True)
        self.tabs.append(("Info & images", frame_fluff))

    def load(self, ent):
        self.orig = copy.deepcopy(ent)
        self._load(ent)
        self.fluff.load(ent.get("fluff"))

    def dump(self):
        out = copy.deepcopy(self.orig)
        name = self.f_name.get_text()
        if name is not CUSTOM:
            if not name:
                raise FormError("The name can't be empty.")
            out["name"] = name
        self._dump(out)
        self.fluff.dump_into(out)
        for key, val in self.orig.items():  # explicit nulls in the original stay as they are
            if val is None and key not in out:
                out[key] = None
        return out

    def _entries(self, out, key, field):
        val = field.get_entries()
        if val is not CUSTOM:
            set_or_pop(out, key, val)

    def _build(self):
        raise NotImplementedError

    def _load(self, ent):
        raise NotImplementedError

    def _dump(self, out):
        raise NotImplementedError


class GenericForm(FormBase):
    def _build(self):
        g = Grid(self.frames[0].inner)
        self.f_name = g.row("Name", Field(g.p, width=50), sticky="we")
        g.section("Description")
        self.e_desc = g.full(EntriesField(g.p, height=16))
        ttk.Label(g.p, text="Other fields of this type (prerequisites, proficiencies, ...) are edited in the JSON tab.",
                  style="Hint.TLabel").grid(row=g.r, column=0, columnspan=2, sticky="w", pady=(8, 0))

    def _load(self, ent):
        self.f_name.set_text(ent.get("name", ""))
        self.e_desc.set_entries(ent.get("entries"))

    def _dump(self, out):
        self._entries(out, "entries", self.e_desc)


SKILLS = ["acrobatics", "animal handling", "arcana", "athletics", "deception", "history", "insight", "intimidation", "investigation",
          "medicine", "nature", "perception", "performance", "persuasion", "religion", "sleight of hand", "stealth", "survival"]
CASTER_PROGRESSIONS = [(None, "Not a spellcaster"), ("full", "Full caster (like a wizard)"), ("1/2", "Half caster (like a paladin)"),
                       ("1/3", "Third caster (like an eldritch knight)"), ("pact", "Pact magic (like a warlock)"), ("artificer", "Artificer")]
SPELL_ABILITIES = [(None, "None"), ("int", "Intelligence"), ("wis", "Wisdom"), ("cha", "Charisma")]
HIT_DICE = [(None, "-"), (6, "d6"), (8, "d8"), (10, "d10"), (12, "d12")]


class LevelFeaturesEditor(ttk.Frame):
    """A class's or subclass's features: level, name and text for each (stored as linked entries, see `split_features`)."""

    def __init__(self, master, with_gain=False):
        super().__init__(master)
        self.with_gain = with_gain
        self.items = None  # list of feature dicts, or None when the entity has no "_features"
        self.index = None
        body = ttk.Frame(self)
        body.pack(fill="both", expand=True)
        left = ttk.Frame(body)
        left.pack(side="left", fill="y")
        self.listbox = tk.Listbox(left, width=32, height=16, exportselection=False, activestyle="none", relief="solid", borderwidth=1,
                                  highlightthickness=0, selectbackground="#2f6fd0", font="TkDefaultFont")
        self.listbox.pack(fill="y", expand=True)
        self.listbox.bind("<<ListboxSelect>>", lambda _: self._on_select())
        buttons = ttk.Frame(left)
        buttons.pack(fill="x", pady=(6, 0))
        self.buttons = []
        for text, cmd in (("+ Add", self.add), ("Remove", self.remove), ("↑", lambda: self.move(-1)), ("↓", lambda: self.move(1))):
            b = ttk.Button(buttons, text=text, command=cmd, width=7 if len(text) > 1 else 3)
            b.pack(side="left", padx=(0, 4))
            self.buttons.append(b)

        right = ttk.Frame(body)
        right.pack(side="left", fill="both", expand=True, padx=(14, 0))
        line = ttk.Frame(right)
        line.pack(fill="x")
        ttk.Label(line, text="Level").pack(side="left", padx=(0, 8))
        self.f_level = Field(line, width=5)
        self.f_level.pack(side="left")
        self.f_level.bind("<KeyRelease>", lambda _: self._update_label())
        ttk.Label(line, text="Name").pack(side="left", padx=(14, 8))
        self.f_name = Field(line, width=36)
        self.f_name.pack(side="left", fill="x", expand=True)
        self.f_name.bind("<KeyRelease>", lambda _: self._update_label())
        self.v_gain = tk.BooleanVar()
        self.cb_gain = ttk.Checkbutton(right, text="Players pick their subclass (or get its next feature) at this level",
                                       variable=self.v_gain, command=self._update_label)
        if with_gain:
            self.cb_gain.pack(anchor="w", pady=(6, 0))
        self.e_entries = EntriesField(right, height=14)
        self.e_entries.pack(fill="both", expand=True, pady=(8, 0))
        self.l_note = ttk.Label(self, text="", style="Hint.TLabel", wraplength=760, justify="left")
        self.l_note.pack(fill="x", pady=(8, 0))

    @staticmethod
    def _label(f):
        star = "  ★" if f.get("_gainSubclassFeature") else ""
        return f"Lv {f.get('level', '?')}  ·  {f.get('name') or '(unnamed)'}{star}"

    def load(self, feats, note=""):
        self.index = None
        self.items = copy.deepcopy(feats) if isinstance(feats, list) else None
        for b in self.buttons:
            b.state(["!disabled"] if self.items is not None else ["disabled"])
        self.l_note.configure(text=note if self.items is not None else "This entry's features can't be edited here.")
        self._show()

    def _show(self, select=0):
        self.index = None
        self.listbox.delete(0, "end")
        for f in self.items or []:
            self.listbox.insert("end", self._label(f))
        if self.items:
            self.listbox.selection_set(max(0, min(select, len(self.items) - 1)))
            self._on_select()
        else:
            for field in (self.f_level, self.f_name):
                field.set_text("")
                field.state(["disabled"])
            self.v_gain.set(False)
            self.e_entries.set_entries([])
            self.e_entries.text.configure(state="disabled")

    def _on_select(self):
        sel = self.listbox.curselection()
        if not sel or self.items is None:
            return
        self.commit()
        self.index = sel[0]
        f = self.items[self.index]
        self.f_level.set_text(f.get("level", ""))
        if "name" in f and not isinstance(f["name"], str):
            self.f_name.set_custom()
        else:
            self.f_name.set_text(f.get("name", ""))
        self.v_gain.set(bool(f.get("_gainSubclassFeature")))
        self.e_entries.set_entries(f.get("entries"))

    def _update_label(self):
        if self.index is None or self.items is None:
            return
        self.commit(strict=False)
        self.listbox.delete(self.index)
        self.listbox.insert(self.index, self._label(self.items[self.index]))
        self.listbox.selection_set(self.index)

    def commit(self, strict=True):
        if self.index is None or self.items is None or self.index >= len(self.items):
            return
        f = self.items[self.index]
        level = self.f_level.get_text()
        if level is not CUSTOM:
            if level.isdigit() and 1 <= int(level) <= 20:
                f["level"] = int(level)
            elif strict:
                raise FormError(f"Feature \"{f.get('name', '')}\": the level must be a whole number from 1 to 20.")
        name = self.f_name.get_text()
        if name is not CUSTOM and (name or "name" in f):
            f["name"] = name
        if self.with_gain:
            if self.v_gain.get():
                f["_gainSubclassFeature"] = True
            else:
                f.pop("_gainSubclassFeature", None)
        entries = self.e_entries.get_entries()
        if entries is not CUSTOM and (entries or "entries" in f):
            f["entries"] = entries

    def add(self):
        if self.items is None:
            return
        self.commit()
        last = self.items[self.index] if self.index is not None else (self.items[-1] if self.items else None)
        level = last.get("level", 1) if last else 1
        self.items.append({"name": "New Feature", "level": level, "entries": ["Describe the feature."]})
        self._show(len(self.items) - 1)
        self.f_name.focus_set()
        self.f_name.select_range(0, "end")

    def remove(self):
        if self.index is None or not self.items:
            return
        i = self.index
        del self.items[i]
        self._show(i)

    def move(self, delta):
        if self.index is None or not self.items:
            return
        self.commit()
        i, j = self.index, self.index + delta
        if 0 <= j < len(self.items):
            self.items[i], self.items[j] = self.items[j], self.items[i]
            self._show(j)

    def dump(self):
        """The features (sorted by level when saved), or None if they couldn't be edited."""
        self.commit()
        if self.items is None:
            return None
        for f in self.items:
            if not str(f.get("name", "")).strip():
                raise FormError("Every feature needs a name.")
        return copy.deepcopy(self.items)


def _dump_features(form, out):
    feats = form.features.dump()
    if feats is not None:
        out["_features"] = feats


class ClassForm(FormBase):
    TAB_TITLES = ("Class", "Features")

    def _build(self):
        g = Grid(self.frames[0].inner)
        self.f_name = g.row("Name", Field(g.p, width=40), sticky="we")
        self.c_hd = g.row("Hit die", Choice(g.p, HIT_DICE, width=8))
        frame, self.v_saves = check_grid(g.p, [(a, a.upper()) for a in ABILITIES], 6)
        g.row("Saving throws", frame)
        g.section("Proficiencies", "Comma-separated. Tags work, e.g. {@item shield|phb|shields}.")
        self.f_armor = g.row("Armor", Field(g.p, width=50), sticky="we")
        self.f_weapons = g.row("Weapons", Field(g.p, width=50), sticky="we")
        self.f_tools = g.row("Tools", Field(g.p, width=50), sticky="we")
        line = g.line()
        ttk.Label(line, text="Choose").pack(side="left")
        self.f_skill_count = Field(line, width=4)
        self.f_skill_count.pack(side="left", padx=6)
        ttk.Label(line, text="from the skills ticked below").pack(side="left")
        g.row("Skills", line)
        self.skills_frame, self.v_skills = check_grid(g.p, [(s, s.title()) for s in SKILLS], 6)
        g.full(self.skills_frame)
        self.l_skills_custom = ttk.Label(g.p, text="", style="Hint.TLabel")
        g.full(self.l_skills_custom)
        g.section("Spellcasting and subclass")
        self.c_caster = g.row("Spellcasting", Choice(g.p, CASTER_PROGRESSIONS))
        self.c_spell_ability = g.row("Spellcasting ability", Choice(g.p, SPELL_ABILITIES))
        self.f_subclass_title = g.row("Subclass title", Field(g.p, width=30))
        ttk.Label(g.p, text="The subclass title is what the class calls its subclasses, e.g. \"Martial Archetype\". Spell slot tables, starting "
                            "equipment and multiclassing are edited in the JSON tab.", style="Hint.TLabel", wraplength=700,
                  justify="left").grid(row=g.r, column=0, columnspan=2, sticky="w", pady=(8, 0))
        self.features = LevelFeaturesEditor(self.frames[1].inner, with_gain=True)
        self.features.pack(fill="both", expand=True)

    def _load(self, ent):
        self.f_name.set_text(ent.get("name", ""))
        hd = ent.get("hd")
        if hd is None:
            self.c_hd.set_value(None)
        elif isinstance(hd, dict) and set(hd) == {"number", "faces"} and hd["number"] == 1:
            self.c_hd.set_value(hd["faces"])
        else:
            self.c_hd.set_custom()
        saves = ent.get("proficiency")
        for a, v in self.v_saves.items():
            v.set(isinstance(saves, list) and a in saves)
        sp = ent.get("startingProficiencies") if isinstance(ent.get("startingProficiencies"), dict) else {}
        for field, key in ((self.f_armor, "armor"), (self.f_weapons, "weapons"), (self.f_tools, "tools")):
            text = comma_list_to_text(sp.get(key))
            if text is None:
                field.set_custom()
            else:
                field.set_text(text)
        skills = sp.get("skills")
        choose = skills[0].get("choose") if (isinstance(skills, list) and len(skills) == 1 and isinstance(skills[0], dict)
                                             and set(skills[0]) == {"choose"}) else None
        self._skills_ok = skills is None or (isinstance(choose, dict) and set(choose) == {"from", "count"} and isinstance(choose["count"], int)
                                             and all(s in SKILLS for s in choose["from"]))
        for s, v in self.v_skills.items():
            v.set(bool(self._skills_ok and choose and s in choose["from"]))
        if self._skills_ok:
            self.f_skill_count.set_text(choose["count"] if choose else "")
        else:
            self.f_skill_count.set_custom()
        self.l_skills_custom.configure(text="" if self._skills_ok else "This class's skill choices use an advanced format: edit them in the JSON tab.")
        self.c_caster.set_value(ent.get("casterProgression"))
        self.c_spell_ability.set_value(ent.get("spellcastingAbility"))
        self.f_subclass_title.set_text(ent.get("subclassTitle", ""))
        self.features.load(ent.get("_features"), "★ = players pick their subclass, or get its next feature, at that level. "
                                                 "Each feature is its own entry on the site, listed under its level.")

    def _dump(self, out):
        hd = self.c_hd.get_value()
        if hd is not CUSTOM:
            set_or_pop(out, "hd", {"number": 1, "faces": hd} if hd else None)
        set_or_pop(out, "proficiency", merge_checked(self.orig.get("proficiency"), ABILITIES, [a for a, v in self.v_saves.items() if v.get()]))
        sp = copy.deepcopy(out.get("startingProficiencies")) if isinstance(out.get("startingProficiencies"), dict) else {}
        for field, key in ((self.f_armor, "armor"), (self.f_weapons, "weapons"), (self.f_tools, "tools")):
            text = field.get_text()
            if text is not CUSTOM:
                set_or_pop(sp, key, text_to_comma_list(text))
        if self._skills_ok:
            ticked = [s for s, v in self.v_skills.items() if v.get()]
            count = self.f_skill_count.get_text()
            if ticked or count:
                n = parse_num(count, "Skills: choose", required=True, integer=True)
                orig = (((self.orig.get("startingProficiencies") or {}).get("skills") or [{}])[0].get("choose") or {}).get("from")
                sp["skills"] = [{"choose": {"from": merge_checked(orig, SKILLS, ticked), "count": n}}]
            else:
                sp.pop("skills", None)
        set_or_pop(out, "startingProficiencies", sp)
        for choice, key in ((self.c_caster, "casterProgression"), (self.c_spell_ability, "spellcastingAbility")):
            val = choice.get_value()
            if val is not CUSTOM:
                set_or_pop(out, key, val)
        title = self.f_subclass_title.get_text()
        if title is not CUSTOM:
            set_or_pop(out, "subclassTitle", title)
        _dump_features(self, out)


class SubclassForm(FormBase):
    TAB_TITLES = ("Subclass", "Features")

    def _build(self):
        g = Grid(self.frames[0].inner)
        self.f_name = g.row("Name", Field(g.p, width=40), sticky="we")
        self.f_short = g.row("Short name", Field(g.p, width=30))
        ttk.Label(g.p, text="The short name is used in links and the class page's subclass buttons, e.g. \"Champion\" for "
                            "\"Champion\" or \"Lore\" for \"College of Lore\". Leave it empty to use the name.",
                  style="Hint.TLabel", wraplength=700, justify="left").grid(row=g.r, column=1, sticky="w")
        g.r += 1
        self.c_class = g.row("Class", Choice(g.p, [(None, "")], width=40, on_change=self._update_levels))
        self.l_levels = ttk.Label(g.p, text="", style="Hint.TLabel")
        self.l_levels.grid(row=g.r, column=1, sticky="w")
        g.r += 1
        ttk.Label(g.p, text="Write the subclass's features in the Features tab. Its spell list and other details are edited in the JSON tab.",
                  style="Hint.TLabel").grid(row=g.r, column=0, columnspan=2, sticky="w", pady=(12, 0))
        self.features = LevelFeaturesEditor(self.frames[1].inner)
        self.features.pack(fill="both", expand=True)

    def _levels_text(self):
        cls = self.c_class.get_value()
        if not isinstance(cls, tuple):
            return ""
        levels = next((lv for n, s, _, lv in known_classes() if (n, s) == cls), [])
        if not levels:
            return f"{cls[0]} has no subclass levels yet: mark them with ★ in the class's Features tab."
        return f"{cls[0]} gets subclass features at level {', '.join(map(str, levels))}. Features at other levels aren't shown on the site."

    def _update_levels(self):
        self.l_levels.configure(text=self._levels_text())

    def _load(self, ent):
        self.f_name.set_text(ent.get("name", ""))
        short = ent.get("shortName")
        self.f_short.set_text("" if short == ent.get("name") else short)
        self.c_class.set_options(class_options(), keep=False)
        self.c_class.set_value((ent.get("className"), ent.get("classSource")))
        self._update_levels()
        self.features.load(ent.get("_features"), self._levels_text())

    def _dump(self, out):
        cls = self.c_class.get_value()
        if cls is not CUSTOM:
            out["className"], out["classSource"] = cls
        if "_copy" not in out and (not out.get("className") or not out.get("classSource")):
            raise FormError("Pick the class this subclass belongs to.")
        short = self.f_short.get_text()
        if short is not CUSTOM:
            out["shortName"] = short or out.get("name")
        _dump_features(self, out)


class SubraceForm(FormBase):
    """A subrace: a name, the race it belongs to, and its own traits. The site merges it into its race as "Race (Subrace)"."""

    def _build(self):
        g = Grid(self.frames[0].inner)
        self.f_name = g.row("Name", Field(g.p, width=50), sticky="we")
        self.c_race = g.row("Race", Choice(g.p, [(None, "")], width=50, on_change=self._update_preview), sticky="w")
        self.l_preview = ttk.Label(g.p, style="Hint.TLabel")
        self.l_preview.grid(row=g.r, column=1, sticky="w", pady=(2, 0))
        g.r += 1
        self.f_name.var.trace_add("write", lambda *_: self._update_preview())
        g.section("Traits")
        self.e_desc = g.full(EntriesField(g.p, height=16))
        ttk.Label(g.p, text="A subrace gets everything from its race; list only what it adds (e.g. its own traits). Ability scores, "
                            "speed, darkvision and proficiencies are edited in the JSON tab.",
                  style="Hint.TLabel", wraplength=700, justify="left").grid(row=g.r, column=0, columnspan=2, sticky="w", pady=(8, 0))

    def _update_preview(self):
        race = self.c_race.get_value()
        name = self.f_name.get_text()
        race_name = race[0] if isinstance(race, tuple) else self.orig.get("raceName", "")
        shown = subrace_name(race_name, name if name is not CUSTOM else self.orig.get("name"))
        self.l_preview.configure(text=f"Shown on the site as \"{shown}\"." if race_name else "")

    def _load(self, ent):
        self.f_name.set_text(ent.get("name", ""))
        self.c_race.set_options(race_options(), keep=False)
        self.c_race.set_value((ent.get("raceName"), ent.get("raceSource")))
        self.e_desc.set_entries(ent.get("entries"))
        self._update_preview()

    def dump(self):
        if not self.f_name.get_text() and not self.orig.get("name"):  # some official subraces have no name (a race's base version)
            out = copy.deepcopy(self.orig)
            self._dump(out)
            self.fluff.dump_into(out)
            return out
        return super().dump()

    def _dump(self, out):
        race = self.c_race.get_value()
        if race is not CUSTOM:
            out["raceName"], out["raceSource"] = race
        if "_copy" not in out and (not out.get("raceName") or not out.get("raceSource")):
            raise FormError("Pick the race this subrace belongs to.")
        self._entries(out, "entries", self.e_desc)


class SpellForm(FormBase):
    TAB_TITLES = ("Spell",)

    def _build(self):
        g = Grid(self.frames[0].inner)
        self.f_name = g.row("Name", Field(g.p, width=50), sticky="we")

        line = g.line()
        self.c_level = Choice(line, SPELL_LEVELS)
        self.c_level.pack(side="left")
        pack_label(line, "School")
        self.c_school = Choice(line, SPELL_SCHOOLS)
        self.c_school.pack(side="left")
        self.v_ritual = tk.BooleanVar()
        ttk.Checkbutton(line, text="Ritual", variable=self.v_ritual).pack(side="left", padx=14)
        g.row("Level", line)

        line = g.line()
        self.f_time_n = Field(line, width=5)
        self.f_time_n.pack(side="left")
        self.c_time = Choice(line, SPELL_TIME_UNITS, on_change=self._sync)
        self.c_time.pack(side="left", padx=(6, 0))
        self.l_trigger = ttk.Label(line, text="Trigger / condition")
        self.l_trigger.pack(side="left", padx=(14, 6))
        self.f_trigger = Field(line, width=40)
        self.f_trigger.pack(side="left", fill="x", expand=True)
        g.row("Casting time", line, sticky="we")

        line = g.line()
        self.c_range = Choice(line, SPELL_RANGES, on_change=self._sync)
        self.c_range.pack(side="left")
        self.f_range_n = Field(line, width=6)
        self.f_range_n.pack(side="left", padx=(6, 4))
        self.l_range_unit = ttk.Label(line, text="feet")
        self.l_range_unit.pack(side="left")
        g.row("Range", line)

        line = g.line()
        self.v_v, self.v_s, self.v_m = tk.BooleanVar(), tk.BooleanVar(), tk.BooleanVar()
        self.chk_comps = []
        for text, var in (("V", self.v_v), ("S", self.v_s), ("M", self.v_m)):
            chk = ttk.Checkbutton(line, text=text, variable=var, command=self._sync)
            chk.pack(side="left", padx=(0, 8))
            self.chk_comps.append(chk)
        pack_label(line, "Material", padx=(8, 6))
        self.f_material = Field(line, width=40)
        self.f_material.pack(side="left", fill="x", expand=True)
        g.row("Components", line, sticky="we")

        line = g.line()
        self.c_dur = Choice(line, SPELL_DURATIONS, on_change=self._sync)
        self.c_dur.pack(side="left")
        self.f_dur_n = Field(line, width=5)
        self.f_dur_n.pack(side="left", padx=6)
        self.v_conc = tk.BooleanVar()
        self.chk_conc = ttk.Checkbutton(line, text="Concentration", variable=self.v_conc)
        self.chk_conc.pack(side="left", padx=8)
        g.row("Duration", line)

        frame, self.v_classes = check_grid(g.p, [(c, c[0]) for c in SPELL_CLASSES], 5)
        g.row("Classes", frame)

        g.section("Description")
        self.e_desc = g.full(EntriesField(g.p, height=9))
        g.section("At higher levels", "Optional. Leave empty if the spell doesn't scale.")
        self.e_higher = g.full(EntriesField(g.p, height=3, hint=False))

        g.section("Search filters", "Used by the filters on the Spells page.")
        frame, self.v_damage = check_grid(g.p, [(d, d.title()) for d in DAMAGE_TYPES], 7)
        g.row("Damage types", frame)
        frame, self.v_saves = check_grid(g.p, [(a, a.title()) for a in ABILITY_FULL], 6)
        g.row("Saving throws", frame)

    def _sync(self):
        unit = self.c_time.get_value()
        for field in (self.f_time_n, self.f_trigger):
            if field.custom and unit is not CUSTOM:
                field.set_text("1" if field is self.f_time_n else "")
        self.f_trigger.set_enabled(unit in ("reaction", "bonus"))

        kind = self.c_range.get_value()
        if self.f_range_n.custom and kind is not CUSTOM:
            self.f_range_n.set_text("")
        has_amount = kind in ("feet", "miles") or kind in SPELL_RANGE_AREA
        self.f_range_n.set_enabled(has_amount)
        self.l_range_unit.configure(text="miles" if kind == "miles" else "feet" if has_amount else "")

        dur = self.c_dur.get_value()
        if self.f_dur_n.custom and dur is not CUSTOM:
            self.f_dur_n.set_text("1")
        self.f_dur_n.set_enabled(dur in SPELL_DURATION_TIMED)
        self.chk_conc.state(["!disabled"] if dur in SPELL_DURATION_TIMED else ["disabled"])

        if not self._comp_custom:
            self.f_material.set_enabled(self.v_m.get())

    def _load(self, e):
        self.f_name.set_text(e.get("name", ""))
        self.c_level.set_value(e.get("level"))
        self.c_school.set_value(e.get("school"))
        self.v_ritual.set(bool((e.get("meta") or {}).get("ritual")))

        # Casting time
        t = e.get("time")
        t0 = t[0] if isinstance(t, list) and len(t) == 1 and isinstance(t[0], dict) else None
        if (t0 and set(t0) <= {"number", "unit", "condition"} and isinstance(t0.get("number"), int)
                and isinstance(t0.get("condition", ""), str) and self.c_time.set_value(t0.get("unit"))):
            self.f_time_n.set_text(t0["number"])
            self.f_trigger.set_text(t0.get("condition", ""))
        else:
            self.c_time.set_custom()
            self.f_time_n.set_custom()
            self.f_trigger.set_custom()

        # Range
        r = e.get("range")
        kind, amount = None, None
        if isinstance(r, dict) and set(r) <= {"type", "distance"}:
            d = r.get("distance")
            if r.get("type") == "special" and d is None:
                kind = "special"
            elif isinstance(d, dict) and set(d) <= {"type", "amount"}:
                if r["type"] == "point" and d.get("type") in SPELL_RANGE_POINT and "amount" not in d:
                    kind = d["type"]
                elif r["type"] == "point" and d.get("type") in ("feet", "miles") and isinstance(d.get("amount"), int):
                    kind, amount = d["type"], d["amount"]
                elif r["type"] in SPELL_RANGE_AREA and d.get("type") == "feet" and isinstance(d.get("amount"), int):
                    kind, amount = r["type"], d["amount"]
        if kind:
            self.c_range.set_value(kind)
            self.f_range_n.set_text(fmt_num(amount))
        else:
            self.c_range.set_custom()
            self.f_range_n.set_custom()

        # Components
        c = e.get("components")
        self._comp_custom = c is not None and not isinstance(c, dict)
        c = c if isinstance(c, dict) else {}
        m = c.get("m")
        self.v_v.set(bool(c.get("v")))
        self.v_s.set(bool(c.get("s")))
        self.v_m.set(m is not None and m is not False)
        mtext = m if isinstance(m, str) else m.get("text", "") if isinstance(m, dict) else ""
        if self._comp_custom or not isinstance(mtext, str):
            self._comp_custom = True
            self.f_material.set_custom()
        else:
            self.f_material.set_text(mtext)
        for chk in self.chk_comps:
            chk.state(["disabled"] if self._comp_custom else ["!disabled"])

        # Duration
        d = e.get("duration")
        d0 = d[0] if isinstance(d, list) and len(d) == 1 and isinstance(d[0], dict) else None
        kind, amount, conc = None, None, False
        if d0 == {"type": "instant"}:
            kind = "instant"
        elif d0 == {"type": "permanent", "ends": ["dispel"]}:
            kind = "permanent"
        elif d0 == {"type": "special"}:
            kind = "special"
        elif (d0 and d0.get("type") == "timed" and set(d0) <= {"type", "duration", "concentration"} and d0.get("concentration", True) is True
              and isinstance(d0.get("duration"), dict) and set(d0["duration"]) <= {"type", "amount"}
              and d0["duration"].get("type") in SPELL_DURATION_TIMED and isinstance(d0["duration"].get("amount"), int)):
            kind, amount, conc = d0["duration"]["type"], d0["duration"]["amount"], bool(d0.get("concentration"))
        if kind:
            self.c_dur.set_value(kind)
            self.f_dur_n.set_text(fmt_num(amount))
            self.v_conc.set(conc)
        else:
            self.c_dur.set_custom()
            self.f_dur_n.set_custom()
            self.v_conc.set(False)

        # Classes
        fcl = (e.get("classes") or {}).get("fromClassList") or [] if isinstance(e.get("classes"), dict) else []
        have = {(x.get("name"), x.get("source")) for x in fcl if isinstance(x, dict)}
        for key, var in self.v_classes.items():
            var.set(key in have)

        self.e_desc.set_entries(e.get("entries"))
        ehl = e.get("entriesHigherLevel")
        if not ehl:
            self.e_higher.set_entries([] if ehl is None else CUSTOM)
        elif (isinstance(ehl, list) and len(ehl) == 1 and isinstance(ehl[0], dict) and set(ehl[0]) == {"type", "name", "entries"}
              and ehl[0]["type"] == "entries" and ehl[0]["name"] == "At Higher Levels"):
            self.e_higher.set_entries(ehl[0]["entries"])
        else:
            self.e_higher.set_custom()

        dmg = e.get("damageInflict") if isinstance(e.get("damageInflict"), list) else []
        for key, var in self.v_damage.items():
            var.set(key in dmg)
        saves = e.get("savingThrow") if isinstance(e.get("savingThrow"), list) else []
        for key, var in self.v_saves.items():
            var.set(key in saves)
        self._sync()

    def _dump(self, out):
        for key, choice in (("level", self.c_level), ("school", self.c_school)):
            val = choice.get_value()
            if val is not CUSTOM:
                out[key] = val

        meta = out.get("meta") if isinstance(out.get("meta"), dict) else {}
        if self.v_ritual.get():
            meta["ritual"] = True
        else:
            meta.pop("ritual", None)
        set_or_pop(out, "meta", meta)

        unit = self.c_time.get_value()
        if unit is not CUSTOM:
            t = {"number": parse_num(self.f_time_n.get_text(), "Casting time", required=True, integer=True), "unit": unit}
            trigger = self.f_trigger.get_text()
            if unit in ("reaction", "bonus") and trigger:
                t["condition"] = trigger
            out["time"] = [t]

        kind = self.c_range.get_value()
        if kind is not CUSTOM:
            if kind == "special":
                out["range"] = {"type": "special"}
            elif kind in SPELL_RANGE_POINT:
                out["range"] = {"type": "point", "distance": {"type": kind}}
            else:
                n = parse_num(self.f_range_n.get_text(), "Range", required=True, integer=True)
                out["range"] = ({"type": "point", "distance": {"type": kind, "amount": n}} if kind in ("feet", "miles")
                                else {"type": kind, "distance": {"type": "feet", "amount": n}})

        if not self._comp_custom:
            comp = copy.deepcopy(self.orig.get("components")) if isinstance(self.orig.get("components"), dict) else {}
            for key, var in (("v", self.v_v), ("s", self.v_s)):
                if var.get():
                    comp[key] = True
                else:
                    comp.pop(key, None)
            if self.v_m.get():
                text = self.f_material.get_text()
                orig_m = comp.get("m")
                if isinstance(orig_m, dict):
                    comp["m"] = {**orig_m, "text": text}
                else:
                    comp["m"] = text or True
            else:
                comp.pop("m", None)
            set_or_pop(out, "components", comp)

        dur = self.c_dur.get_value()
        if dur is not CUSTOM:
            if dur in SPELL_DURATION_TIMED:
                d = {"type": "timed", "duration": {"type": dur, "amount": parse_num(self.f_dur_n.get_text(), "Duration", required=True, integer=True)}}
                if self.v_conc.get():
                    d["concentration"] = True
            elif dur == "permanent":
                d = {"type": "permanent", "ends": ["dispel"]}
            else:
                d = {"type": dur}
            out["duration"] = [d]

        classes = copy.deepcopy(self.orig.get("classes")) if isinstance(self.orig.get("classes"), dict) else {}
        fcl = classes.get("fromClassList") if isinstance(classes.get("fromClassList"), list) else []
        ours = {(x.get("name"), x.get("source")) for x in fcl if isinstance(x, dict) and (x.get("name"), x.get("source")) in self.v_classes}
        chosen = [key for key, var in self.v_classes.items() if var.get()]
        if ours != set(chosen):
            fcl = [x for x in fcl if not (isinstance(x, dict) and (x.get("name"), x.get("source")) in self.v_classes)]
            fcl += [{"name": n, "source": s} for n, s in chosen]
        set_or_pop(classes, "fromClassList", fcl)
        set_or_pop(out, "classes", classes)

        self._entries(out, "entries", self.e_desc)
        higher = self.e_higher.get_entries()
        if higher is not CUSTOM:
            set_or_pop(out, "entriesHigherLevel", [{"type": "entries", "name": "At Higher Levels", "entries": higher}] if higher else None)

        set_or_pop(out, "damageInflict", merge_checked(self.orig.get("damageInflict"), DAMAGE_TYPES, [k for k, v in self.v_damage.items() if v.get()]))
        set_or_pop(out, "savingThrow", merge_checked(self.orig.get("savingThrow"), ABILITY_FULL, [k for k, v in self.v_saves.items() if v.get()]))


class ItemForm(FormBase):
    TAB_TITLES = ("Item",)

    def _build(self):
        g = Grid(self.frames[0].inner)
        self.f_name = g.row("Name", Field(g.p, width=50), sticky="we")

        line = g.line()
        self.c_cat = Choice(line, ITEM_CATEGORIES, on_change=self._sync)
        self.c_cat.pack(side="left")
        pack_label(line, "Rarity")
        self.c_rarity = Choice(line, ITEM_RARITIES)
        self.c_rarity.pack(side="left")
        g.row("Type", line)

        line = g.line()
        self.c_attune = Choice(line, ITEM_ATTUNE, on_change=self._sync)
        self.c_attune.pack(side="left")
        self.f_attune = Field(line, width=34)
        self.f_attune.pack(side="left", padx=6)
        ttk.Label(line, text="e.g. \"by a wizard\"", style="Hint.TLabel").pack(side="left")
        g.row("Attunement", line)

        line = g.line()
        self.f_value = Field(line, width=8)
        self.f_value.pack(side="left")
        ttk.Label(line, text="gp").pack(side="left", padx=(4, 0))
        pack_label(line, "Weight", padx=(20, 6))
        self.f_weight = Field(line, width=6)
        self.f_weight.pack(side="left")
        ttk.Label(line, text="lb.").pack(side="left", padx=(4, 0))
        pack_label(line, "Charges", padx=(20, 6))
        self.f_charges = Field(line, width=5)
        self.f_charges.pack(side="left")
        g.row("Value", line)

        # Weapon
        self.box_weapon = ttk.LabelFrame(g.p, text="Weapon", padding=(10, 6))
        gw = Grid(self.box_weapon)
        line = gw.line()
        self.c_wcat = Choice(line, ITEM_WEAPON_CATEGORIES)
        self.c_wcat.pack(side="left")
        pack_label(line, "Magic bonus")
        self.f_bonus_weapon = Field(line, width=5)
        self.f_bonus_weapon.pack(side="left")
        ttk.Label(line, text="e.g. +1", style="Hint.TLabel").pack(side="left", padx=6)
        gw.row("Category", line)
        line = gw.line()
        self.f_dmg1 = Field(line, width=8)
        self.f_dmg1.pack(side="left")
        self.c_dmgtype = Choice(line, [("", "-")] + DAMAGE_CODES)
        self.c_dmgtype.pack(side="left", padx=6)
        pack_label(line, "Versatile")
        self.f_dmg2 = Field(line, width=8)
        self.f_dmg2.pack(side="left")
        gw.row("Damage", line)
        line = gw.line()
        self.f_range = Field(line, width=10)
        self.f_range.pack(side="left")
        ttk.Label(line, text="e.g. 80/320 (ranged and thrown weapons)", style="Hint.TLabel").pack(side="left", padx=6)
        gw.row("Range", line)
        frame, self.v_props = check_grid(self.box_weapon, ITEM_PROPERTIES, 5)
        gw.row("Properties", frame)
        self.frame_my_props = ttk.Frame(self.box_weapon)
        gw.row("Your properties", self.frame_my_props)
        self.v_my_props = {}
        self.row_weapon = g.full(self.box_weapon)

        # Armor
        self.box_armor = ttk.LabelFrame(g.p, text="Armor", padding=(10, 6))
        ga = Grid(self.box_armor)
        line = ga.line()
        self.f_ac = Field(line, width=5)
        self.f_ac.pack(side="left")
        pack_label(line, "Magic bonus")
        self.f_bonus_ac = Field(line, width=5)
        self.f_bonus_ac.pack(side="left")
        pack_label(line, "Strength needed")
        self.f_strength = Field(line, width=5)
        self.f_strength.pack(side="left")
        self.v_stealth = tk.BooleanVar()
        ttk.Checkbutton(line, text="Stealth disadvantage", variable=self.v_stealth).pack(side="left", padx=14)
        ga.row("Armor Class", line)
        self.row_armor = g.full(self.box_armor)

        g.section("Description")
        self.e_desc = g.full(EntriesField(g.p, height=10))

    def _sync(self):
        cat = self.c_cat.get_value()
        if cat in ITEM_WEAPONS or self._has_weapon_data:
            self.box_weapon.grid()
        else:
            self.box_weapon.grid_remove()
        if cat in ITEM_ARMORS or self._has_armor_data:
            self.box_armor.grid()
        else:
            self.box_armor.grid_remove()
        att = self.c_attune.get_value()
        if self.f_attune.custom and att is not CUSTOM:
            self.f_attune.set_text("")
        self.f_attune.set_enabled(att == "by")

    def _load(self, e):
        self.f_name.set_text(e.get("name", ""))
        typ = e.get("type")
        if typ is None:
            self._cat = "wondrous" if e.get("wondrous") else ""
        else:
            self._cat = typ
        self.c_cat.set_value(self._cat)
        self.c_rarity.set_value(e.get("rarity", "none") if "rarity" in e else "none")
        if "rarity" not in e:
            self.c_rarity.set_custom()  # keep "no rarity" as it is

        att = e.get("reqAttune")
        if att is None or att is False:
            self.c_attune.set_value("no")
            self.f_attune.set_text("")
        elif att is True:
            self.c_attune.set_value("yes")
            self.f_attune.set_text("")
        elif isinstance(att, str) and att:
            self.c_attune.set_value("by")
            self.f_attune.set_text(att)
        else:
            self.c_attune.set_custom()
            self.f_attune.set_custom()

        value = e.get("value")
        if value is None:
            self.f_value.set_text("")
        elif isinstance(value, int) and not isinstance(value, bool):
            self.f_value.set_text(str(value // 100) if value % 100 == 0 else f"{value / 100:g}")
        else:
            self.f_value.set_custom()
        for field, key in ((self.f_weight, "weight"), (self.f_ac, "ac"), (self.f_charges, "charges")):
            val = e.get(key)
            if val is None:
                field.set_text("")
            elif isinstance(val, (int, float)) and not isinstance(val, bool) and (key == "weight" or isinstance(val, int)):
                field.set_text(fmt_num(val))
            else:
                field.set_custom()
        for field, key in ((self.f_bonus_weapon, "bonusWeapon"), (self.f_bonus_ac, "bonusAc"), (self.f_dmg1, "dmg1"),
                           (self.f_dmg2, "dmg2"), (self.f_range, "range"), (self.f_strength, "strength")):
            val = e.get(key)
            if val is None:
                field.set_text("")
            elif isinstance(val, str) and val == val.strip():
                field.set_text(val)
            else:
                field.set_custom()
        self.c_wcat.set_value(e.get("weaponCategory", ""))
        self.c_dmgtype.set_value(e.get("dmgType", ""))
        props = e.get("property") if isinstance(e.get("property"), list) else []
        for key, var in self.v_props.items():
            var.set(key in props)
        self._load_my_props(props)
        self.v_stealth.set(bool(e.get("stealth")))

        self._has_weapon_data = any(k in e for k in ("weaponCategory", "dmg1", "dmgType", "property", "bonusWeapon"))
        self._has_armor_data = any(k in e for k in ("ac", "bonusAc", "strength", "stealth"))
        self.e_desc.set_entries(e.get("entries"))
        self._sync()

    def _load_my_props(self, props):
        """Checkboxes for the item properties of your books (uid "ABBR|SOURCE", matched like the site: any case)."""
        for child in self.frame_my_props.winfo_children():
            child.destroy()
        self.v_my_props = {}
        options = []
        for uid, label in known_item_properties():
            key = next((p for p in props if isinstance(p, str) and p.lower() == uid.lower()), uid)  # keep the item's spelling
            options.append((key, label))
            self.v_my_props[key] = None
        if not options:
            ttk.Label(self.frame_my_props, text="None yet. Create one with + New > Item property.", style="Hint.TLabel").pack(anchor="w")
            return
        frame, self.v_my_props = check_grid(self.frame_my_props, options, 3)
        frame.pack(anchor="w")
        for key, var in self.v_my_props.items():
            var.set(key in props)

    def _dump(self, out):
        cat = self.c_cat.get_value()
        if cat is not CUSTOM and cat != self._cat:
            if cat == "wondrous":
                out.pop("type", None)
                out["wondrous"] = True
            else:
                set_or_pop(out, "type", cat)
                out.pop("wondrous", None)
        weapon_shown = cat in ITEM_WEAPONS or self._has_weapon_data
        armor_shown = cat in ITEM_ARMORS or self._has_armor_data

        rarity = self.c_rarity.get_value()
        if rarity is not CUSTOM:
            out["rarity"] = rarity

        att = self.c_attune.get_value()
        if att == "no":
            out.pop("reqAttune", None)
        elif att == "yes":
            out["reqAttune"] = True
        elif att == "by":
            text = self.f_attune.get_text()
            if not text:
                raise FormError("Attunement: describe who can attune (e.g. \"by a wizard\"), or pick \"Yes\".")
            out["reqAttune"] = text

        val = self.f_value.get_text()
        if val is not CUSTOM:
            gp = parse_num(val, "Value")
            set_or_pop(out, "value", None if gp is None else int(round(gp * 100)))
        for field, key, label, integer, shown in ((self.f_weight, "weight", "Weight", False, True), (self.f_charges, "charges", "Charges", True, True),
                                                  (self.f_ac, "ac", "Armor Class", True, armor_shown)):
            val = field.get_text()
            if val is not CUSTOM and shown:
                set_or_pop(out, key, parse_num(val, label, integer=integer))

        if weapon_shown:
            for field, key in ((self.f_bonus_weapon, "bonusWeapon"), (self.f_dmg1, "dmg1"), (self.f_dmg2, "dmg2"), (self.f_range, "range")):
                val = field.get_text()
                if val is not CUSTOM:
                    set_or_pop(out, key, val)
            for choice, key in ((self.c_wcat, "weaponCategory"), (self.c_dmgtype, "dmgType")):
                val = choice.get_value()
                if val is not CUSTOM:
                    set_or_pop(out, key, val)
            set_or_pop(out, "property", merge_checked(self.orig.get("property"), [k for k, _ in ITEM_PROPERTIES],
                                                      [k for k, v in self.v_props.items() if v.get()]))
            if self.v_my_props:
                set_or_pop(out, "property", merge_checked(out.get("property"), list(self.v_my_props),
                                                          [k for k, v in self.v_my_props.items() if v.get()]))
        if armor_shown:
            for field, key in ((self.f_bonus_ac, "bonusAc"), (self.f_strength, "strength")):
                val = field.get_text()
                if val is not CUSTOM:
                    set_or_pop(out, key, val)
            if self.v_stealth.get():
                out["stealth"] = True
            elif self.orig.get("stealth") is not False:
                out.pop("stealth", None)

        self._entries(out, "entries", self.e_desc)


class FeaturesEditor(ttk.Frame):
    """Edit a creature's traits / actions / bonus actions / reactions / legendary actions."""

    def __init__(self, master):
        super().__init__(master)
        self.data = {}
        self.section = "action"
        self.index = None
        self.lookup = None  # set by EntityEditor: where "Insert from..." finds other creatures

        tabs = ttk.Frame(self)
        tabs.pack(fill="x", pady=(0, 8))
        self.v_section = tk.StringVar(value=self.section)
        self.section_buttons = {}
        for prop, label in MONSTER_SECTIONS:
            btn = ttk.Radiobutton(tabs, text=label, value=prop, variable=self.v_section, style="Toolbutton", command=self._on_section)
            btn.pack(side="left", padx=(0, 2))
            self.section_buttons[prop] = (btn, label)

        body = ttk.Frame(self)
        body.pack(fill="both", expand=True)
        left = ttk.Frame(body)
        left.pack(side="left", fill="y")
        self.listbox = tk.Listbox(left, width=26, height=14, exportselection=False, activestyle="none", relief="solid", borderwidth=1,
                                  highlightthickness=0, selectbackground="#2f6fd0", font="TkDefaultFont")
        self.listbox.pack(fill="y", expand=True)
        self.listbox.bind("<<ListboxSelect>>", lambda _: self._on_select())
        buttons = ttk.Frame(left)
        buttons.pack(fill="x", pady=(6, 0))
        for text, cmd in (("+ Add", self.add), ("Remove", self.remove), ("↑", lambda: self.move(-1)), ("↓", lambda: self.move(1))):
            ttk.Button(buttons, text=text, command=cmd, width=7 if len(text) > 1 else 3).pack(side="left", padx=(0, 4))
        ttk.Button(left, text="Insert from another creature...", command=self.insert_from).pack(fill="x", pady=(6, 0))

        right = ttk.Frame(body)
        right.pack(side="left", fill="both", expand=True, padx=(14, 0))
        line = ttk.Frame(right)
        line.pack(fill="x")
        ttk.Label(line, text="Name").pack(side="left", padx=(0, 8))
        self.f_name = Field(line, width=40)
        self.f_name.pack(side="left", fill="x", expand=True)
        self.f_name.bind("<KeyRelease>", lambda _: self._update_label())
        self.e_entries = EntriesField(right, height=12)
        self.e_entries.pack(fill="both", expand=True, pady=(8, 0))
        self.l_note = ttk.Label(self, text="", style="Hint.TLabel")
        self.l_note.pack(fill="x", pady=(8, 0))

    def load(self, ent):
        self.index = None
        self.data = {}
        for prop, _ in MONSTER_SECTIONS:
            val = ent.get(prop)
            if val is None or (isinstance(val, list) and all(isinstance(f, dict) for f in val)):
                self.data[prop] = copy.deepcopy(val)
            else:
                self.data[prop] = CUSTOM
        notes = []
        if "spellcasting" in ent:
            notes.append("Spellcasting is edited in the JSON tab.")
        if any(v is CUSTOM for v in self.data.values()):
            notes.append("Sections marked * use an advanced format: edit them in the JSON tab.")
        self.l_note.configure(text="   ".join(notes))
        self.section = "trait" if self.data.get("trait") else "action"
        self.v_section.set(self.section)
        self._refresh_buttons()
        self._show_section()

    def _refresh_buttons(self):
        for prop, (btn, label) in self.section_buttons.items():
            lst = self.data.get(prop)
            suffix = " *" if lst is CUSTOM else f" ({len(lst)})" if lst else ""
            btn.configure(text=label + suffix)

    def _on_section(self):
        self.commit()
        self.section = self.v_section.get()
        self._show_section()

    def _items(self):
        lst = self.data.get(self.section)
        return None if lst is CUSTOM else (lst or [])

    def _show_section(self):
        self.index = None
        self.listbox.delete(0, "end")
        items = self._items()
        if items is None:
            self.listbox.insert("end", "(edit in JSON tab)")
            self.listbox.configure(state="disabled")
        else:
            self.listbox.configure(state="normal")
            for f in items:
                self.listbox.insert("end", f.get("name") or "(unnamed)")
        if items:
            self.listbox.selection_set(0)
            self._on_select()
        else:
            self.f_name.set_text("")
            self.f_name.state(["disabled"])
            self.e_entries.set_entries([])
            self.e_entries.text.configure(state="disabled")

    def _on_select(self):
        sel = self.listbox.curselection()
        items = self._items()
        if not sel or items is None:
            return
        self.commit()
        self.index = sel[0]
        f = items[self.index]
        if "name" in f and not isinstance(f["name"], str):
            self.f_name.set_custom()
        else:
            self.f_name.set_text(f.get("name", ""))
        self.e_entries.set_entries(f.get("entries"))

    def _update_label(self):
        items = self._items()
        if self.index is None or items is None:
            return
        name = self.f_name.get_text()
        if name is not CUSTOM:
            self.listbox.delete(self.index)
            self.listbox.insert(self.index, name or "(unnamed)")
            self.listbox.selection_set(self.index)

    def commit(self):
        items = self._items()
        if self.index is None or items is None or self.index >= len(items):
            return
        f = items[self.index]
        name = self.f_name.get_text()
        if name is not CUSTOM and (name or "name" in f):
            f["name"] = name
        entries = self.e_entries.get_entries()
        if entries is not CUSTOM and (entries or "entries" in f):
            f["entries"] = entries

    def add(self):
        if self._items() is None:
            return
        self.commit()
        if self.data.get(self.section) is None:
            self.data[self.section] = []
        self.data[self.section].append({"name": "New feature", "entries": ["Description."]})
        self._refresh_buttons()
        self._show_section()
        self.listbox.selection_clear(0, "end")
        self.listbox.selection_set("end")
        self.index = None
        self._on_select()
        self.f_name.focus_set()
        self.f_name.select_range(0, "end")

    def insert_from(self):
        if self._items() is None:
            return
        blocks = ask_abilities(self.winfo_toplevel(), self.lookup or CreatureLookup(), self.section)
        if blocks:
            self.insert_blocks(blocks)

    def insert_blocks(self, blocks):
        """Add copies of `blocks` at the end of the section shown and select the first one."""
        if self._items() is None:
            return
        self.commit()
        if self.data.get(self.section) is None:
            self.data[self.section] = []
        first = len(self.data[self.section])
        self.data[self.section].extend(copy.deepcopy(b) for b in blocks)
        self._refresh_buttons()
        self._show_section()
        self.listbox.selection_clear(0, "end")
        self.listbox.selection_set(first)
        self.listbox.see(first)
        self.index = None
        self._on_select()

    def remove(self):
        items = self._items()
        if self.index is None or not items:
            return
        del items[self.index]
        self.index = None
        self._refresh_buttons()
        self._show_section()

    def move(self, delta):
        items = self._items()
        if self.index is None or not items:
            return
        self.commit()
        j = self.index + delta
        if 0 <= j < len(items):
            items[self.index], items[j] = items[j], items[self.index]
            self._show_section()
            self.listbox.selection_clear(0, "end")
            self.listbox.selection_set(j)
            self.index = None
            self._on_select()

    def dump_into(self, out):
        self.commit()
        for prop, _ in MONSTER_SECTIONS:
            val = self.data.get(prop)
            if val is CUSTOM:
                continue
            if val or prop in out and val is not None:
                out[prop] = val
            else:
                out.pop(prop, None)


class ItemPropertyForm(FormBase):
    """A weapon (or item) property of your own, like Finesse or Versatile. Items list it in "property" as "ABBR|SOURCE"."""

    def _build(self):
        g = Grid(self.frames[0].inner)
        self.f_name = g.row("Name", Field(g.p, width=40), sticky="we")
        line = g.line()
        self.f_abbr = Field(line, width=8)
        self.f_abbr.pack(side="left")
        ttk.Label(line, text="A short code, unique in this book, e.g. SV for Silvered", style="Hint.TLabel").pack(side="left", padx=6)
        g.row("Abbreviation", line)
        g.section("Description", "What the property does. The site shows it when you hover over the property on an item.")
        self.e_desc = g.full(EntriesField(g.p, height=12))
        ttk.Label(g.p, text="To give the property to a weapon, open the weapon and tick it under \"Your properties\".",
                  style="Hint.TLabel").grid(row=g.r, column=0, columnspan=2, sticky="w", pady=(8, 0))

    def _load(self, e):
        name, entries = e.get("name"), e.get("entries")
        block = entries[0] if isinstance(entries, list) and len(entries) == 1 and isinstance(entries[0], dict) else None
        if entries is None or (block and set(block) <= {"type", "name", "entries"} and block.get("type") == "entries"
                               and (name is None or block.get("name") == name)):
            self._block = True  # the usual shape: one block named after the property
            self.f_name.set_text(name or (block or {}).get("name", ""))
            self.e_desc.set_entries((block or {}).get("entries"))
        else:
            self._block = False
            self.f_name.set_text(name or "")
            self.e_desc.set_entries(entries)
        abbr = e.get("abbreviation")
        if isinstance(abbr, str):
            self.f_abbr.set_text(abbr)
        else:
            self.f_abbr.set_custom()

    def _dump(self, out):
        abbr = self.f_abbr.get_text()
        if abbr is not CUSTOM:
            if not abbr or "|" in abbr or "," in abbr or abbr != abbr.strip():
                raise FormError("The abbreviation is required, and can't contain | or a comma.")
            out["abbreviation"] = abbr
        desc = self.e_desc.get_entries()
        if not self._block:
            if desc is not CUSTOM:
                set_or_pop(out, "entries", desc)
        elif desc is not CUSTOM:
            if desc:
                out["entries"] = [{"type": "entries", "name": out.get("name", ""), "entries": desc}]
            else:
                out.pop("entries", None)
        elif isinstance(out.get("entries"), list) and out["entries"]:
            out["entries"][0]["name"] = out.get("name", "")


def item_property_name(p):
    entries = p.get("entries")
    block = entries[0] if isinstance(entries, list) and entries and isinstance(entries[0], dict) else {}
    return p.get("name") or block.get("name") or p.get("abbreviation", "")


def known_item_properties(books=None):
    """[(uid "ABBR|SOURCE", label)] of the item properties in your books."""
    out = []
    for book in (list_books()[0] if books is None else books):
        for p in book.data.get("itemProperty", []):
            if isinstance(p, dict) and p.get("abbreviation"):
                src = p.get("source", book.id)
                out.append((f"{p['abbreviation']}|{src}", f"{item_property_name(p)} ({src})"))
    return out


TOKEN_HINT = "The round picture next to the stat block on the site. Pictures from your computer are copied into homebrew/images/."


def speed_to_text(val):
    """A creature speed as text: 30, or 30 (hover) for {"number": 30, "condition": "(hover)"}. None if it can't be shown."""
    if isinstance(val, int) and not isinstance(val, bool):
        return str(val)
    if (isinstance(val, dict) and set(val) == {"number", "condition"} and isinstance(val["number"], int) and not isinstance(val["number"], bool)
            and isinstance(val["condition"], str) and val["condition"] and val["condition"] == val["condition"].strip()):
        return f"{val['number']} {val['condition']}"
    return None


def text_to_speed(text, label):
    text = (text or "").strip()
    if not text:
        return None
    m = re.fullmatch(r"(\d+)(?:\s*(?:ft\.?|feet))?(?:\s+(.+))?", text)
    if not m:
        raise FormError(f"{label} must be a number of feet, optionally followed by a note: 30  or  30 (hover)")
    n = int(m.group(1))
    return {"number": n, "condition": m.group(2).strip()} if m.group(2) else n


NONMAGICAL_PHYSICAL = ["bludgeoning", "piercing", "slashing"]
NONMAGICAL_RESIST = {"resist": NONMAGICAL_PHYSICAL, "note": "from non-magical weapons", "cond": True}


def is_nonmagical_resist(r):
    """Resistance to all physical damage from nonmagical attacks / weapons, in any of the official wordings."""
    return (isinstance(r, dict) and set(r) == {"resist", "note", "cond"} and r["cond"] is True
            and isinstance(r["resist"], list) and sorted(map(str, r["resist"])) == NONMAGICAL_PHYSICAL
            and re.fullmatch(r"from non-?magical (attacks|weapons)", str(r["note"])) is not None)


class MonsterForm(FormBase):
    TAB_TITLES = ("Creature", "Stats", "Traits & actions")

    def _build(self):
        g = Grid(self.frames[0].inner)
        self.f_name = g.row("Name", Field(g.p, width=50), sticky="we")

        line = g.line()
        self.f_token = Field(line, width=40)
        self.f_token.pack(side="left", fill="x", expand=True)
        ttk.Button(line, text="From a file...", command=lambda: self._set_token(ask_picture_file(self.f_token))).pack(side="left", padx=(6, 0))
        ttk.Button(line, text="Web link...", command=lambda: self._set_token(ask_picture_link(self.f_token))).pack(side="left", padx=4)
        ttk.Button(line, text="Remove", command=lambda: self._set_token("")).pack(side="left")
        g.row("Token", line, sticky="we")
        self.l_token = ttk.Label(g.p, text="", style="Hint.TLabel")
        self.l_token.grid(row=g.r, column=1, sticky="w")
        g.r += 1

        line = g.line()
        self.c_size = Choice(line, SIZES)
        self.c_size.pack(side="left")
        pack_label(line, "Type")
        self.c_type = Choice(line, CREATURE_TYPES)
        self.c_type.pack(side="left")
        pack_label(line, "Tags")
        self.f_tags = Field(line, width=18)
        self.f_tags.pack(side="left")
        ttk.Label(line, text="e.g. goblinoid", style="Hint.TLabel").pack(side="left", padx=6)
        g.row("Size", line)
        self.c_align = g.row("Alignment", Choice(g.p, ALIGNMENTS))
        line = g.line()
        self.c_cr = Choice(line, [NO_CR] + CRS, width=6)
        self.c_cr.pack(side="left")
        pack_label(line, "In its lair")
        self.c_cr_lair = Choice(line, [(None, "-")] + CRS, width=6)
        self.c_cr_lair.pack(side="left")
        g.row("Challenge", line)
        ttk.Label(g.p, text="\"None\" for creatures without a CR, such as summons and companions (their stats scale with you).",
                  style="Hint.TLabel").grid(row=g.r, column=1, sticky="w")
        g.r += 1

        frame, self.v_envs = check_grid(g.p, ENVIRONMENTS, 6)
        g.row("Environment", frame)
        line = g.line()
        self.f_planes = Field(line, width=40)
        self.f_planes.pack(side="left")
        ttk.Label(line, text="e.g. feywild, abyss", style="Hint.TLabel").pack(side="left", padx=6)
        g.row("Planes", line)

        line = g.line()
        self.f_ac = Field(line, width=5)
        self.f_ac.pack(side="left")
        pack_label(line, "from")
        self.f_ac_from = Field(line, width=36)
        self.f_ac_from.pack(side="left", fill="x", expand=True)
        g.row("Armor Class", line, sticky="we")
        ttk.Label(g.p, text="\"from\" is optional, e.g. natural armor  or  {@item leather armor|phb}, {@item shield|phb}",
                  style="Hint.TLabel").grid(row=g.r, column=1, sticky="w")
        g.r += 1

        line = g.line()
        self.f_hp = Field(line, width=5)
        self.f_hp.pack(side="left")
        pack_label(line, "formula")
        self.f_hp_formula = Field(line, width=14)
        self.f_hp_formula.pack(side="left")
        ttk.Label(line, text="e.g. 2d8 + 2", style="Hint.TLabel").pack(side="left", padx=6)
        g.row("Hit Points", line)
        self.f_hp_special = g.row("  or special", Field(g.p, width=50), sticky="we")
        ttk.Label(g.p, text="Instead of a number, e.g. 5 + five times your druid level", style="Hint.TLabel").grid(row=g.r, column=1, sticky="w")
        g.r += 1

        line = g.line()
        self.f_speeds = {}
        for i, key in enumerate(SPEEDS):
            if i:
                pack_label(line, key.title())
            field = Field(line, width=9)
            field.pack(side="left")
            self.f_speeds[key] = field
        self.v_hover = tk.BooleanVar()
        self.chk_hover = ttk.Checkbutton(line, text="Hover", variable=self.v_hover)
        self.chk_hover.pack(side="left", padx=14)
        g.row("Speed (walk)", line)
        ttk.Label(g.p, text="Feet, optionally with a note: 30 (hover). Leave a speed empty if the creature doesn't have it.", style="Hint.TLabel").grid(row=g.r, column=1, sticky="w")
        g.r += 1

        # Stats tab
        g = Grid(self.frames[1].inner)
        grid = ttk.Frame(g.p)
        self.f_scores, self.f_saves = {}, {}
        ttk.Label(grid, text="Score").grid(row=1, column=0, sticky="w", padx=(0, 10))
        ttk.Label(grid, text="Save").grid(row=2, column=0, sticky="w", padx=(0, 10))
        for i, ab in enumerate(ABILITIES):
            ttk.Label(grid, text=ab.upper(), style="Section.TLabel").grid(row=0, column=i + 1)
            self.f_scores[ab] = Field(grid, width=5, justify="center")
            self.f_scores[ab].grid(row=1, column=i + 1, padx=3, pady=2)
            self.f_saves[ab] = Field(grid, width=5, justify="center")
            self.f_saves[ab].grid(row=2, column=i + 1, padx=3, pady=2)
        g.full(grid)
        ttk.Label(g.p, text="Saves are optional and only for proficient saves, e.g. +5", style="Hint.TLabel").grid(row=g.r, column=0, columnspan=2, sticky="w")
        g.r += 1

        g.section("Senses and skills", "Comma-separated lists.")
        self.f_skills = g.row("Skills", Field(g.p, width=50), sticky="we")
        ttk.Label(g.p, text="e.g. perception +5, stealth +6", style="Hint.TLabel").grid(row=g.r, column=1, sticky="w")
        g.r += 1
        self.f_senses = g.row("Senses", Field(g.p, width=50), sticky="we")
        ttk.Label(g.p, text="e.g. darkvision 60 ft.", style="Hint.TLabel").grid(row=g.r, column=1, sticky="w")
        g.r += 1
        self.f_passive = g.row("Passive Perception", Field(g.p, width=5))
        self.f_languages = g.row("Languages", Field(g.p, width=50), sticky="we")

        g.section("Defenses", "Comma-separated, e.g. fire, poison   /   charmed, frightened")
        self.f_resist = g.row("Resistances", Field(g.p, width=50), sticky="we")
        self.v_nonmagical = tk.BooleanVar()
        self.cb_nonmagical = g.row("", ttk.Checkbutton(g.p, text="+ bludgeoning, piercing and slashing from non-magical weapons",
                                                       variable=self.v_nonmagical, command=self._on_nonmagical))
        self.f_immune = g.row("Immunities", Field(g.p, width=50), sticky="we")
        self.f_vuln = g.row("Vulnerabilities", Field(g.p, width=50), sticky="we")
        self.f_cond = g.row("Condition immunities", Field(g.p, width=50), sticky="we")

        # Traits & actions tab
        self.features = FeaturesEditor(self.frames[2].inner)
        self.features.pack(fill="both", expand=True)

    def _on_nonmagical(self):
        """Ticked: drop the same resistance typed by hand, so it isn't listed twice."""
        text = self.f_resist.get_text()
        if self.v_nonmagical.get() and text is not CUSTOM:
            self.f_resist.set_text(re.sub(r"(^|,)\s*bludgeoning\s*,\s*piercing,?\s*and slashing from non-?magical (attacks|weapons)\s*(?=,|$)", "",
                                          text, flags=re.I).strip(" ,"))

    def _set_token(self, url):
        if url is None:  # dialog cancelled
            return
        self.f_token.set_text(url)
        self._token_changed = True
        self.l_token.configure(text=TOKEN_HINT)

    def _load_token(self, e):
        self._token_changed = False
        href, ref = e.get("tokenHref"), e.get("token")
        hint = TOKEN_HINT
        if isinstance(href, dict) and set(href) == {"type", "url"} and href["type"] == "external" and isinstance(href["url"], str):
            self.f_token.set_text(href["url"])
        elif href is None and not e.get("tokenUrl"):
            self.f_token.set_text("")
            if isinstance(ref, dict) and ref.get("name"):
                hint = f"Shows the token of {ref['name']} ({ref.get('source', '')}). Pick a picture to use your own instead."
            elif e.get("hasToken"):
                hint = "\"hasToken\" is set, but there's no token file for your book: pick a picture, or click Remove."
        else:
            self.f_token.set_custom()
        self.l_token.configure(text=hint)

    def _dump_token(self, out):
        url = self.f_token.get_text()
        href = self.orig.get("tokenHref")
        old_url = href.get("url") if isinstance(href, dict) else None
        if url is CUSTOM or (url or None) == old_url and not self._token_changed:
            return  # token unchanged
        for key in ("tokenHref", "token", "tokenUrl", "hasToken"):
            out.pop(key, None)
        if url:
            out["tokenHref"] = {"type": "external", "url": url}

    def _load(self, e):
        self.f_name.set_text(e.get("name", ""))
        self._load_token(e)
        size = e.get("size")
        if not (isinstance(size, list) and len(size) == 1 and self.c_size.set_value(size[0])):
            self.c_size.set_custom()

        typ = e.get("type")
        if isinstance(typ, str) and self.c_type.set_value(typ):
            self.f_tags.set_text("")
        elif (isinstance(typ, dict) and set(typ) <= {"type", "tags"} and isinstance(typ.get("type"), str)
              and comma_list_to_text(typ.get("tags")) is not None and self.c_type.set_value(typ["type"])):
            self.f_tags.set_text(comma_list_to_text(typ.get("tags")))
        else:
            self.c_type.set_custom()
            self.f_tags.set_custom()

        self.c_align.set_value(e.get("alignment"))
        cr = e.get("cr")
        if isinstance(cr, dict) and set(cr) == {"cr", "lair"} and isinstance(cr["cr"], str) and isinstance(cr["lair"], str):
            cr, lair = cr["cr"], cr["lair"]
        else:
            lair = None
        if not (self.c_cr.set_value(cr) and self.c_cr_lair.set_value(lair)):
            self.c_cr.set_custom()
            self.c_cr_lair.set_custom()

        envs = e.get("environment")
        basic = {v for v, _ in ENVIRONMENTS}
        planes = comma_list_to_text([x[len(PLANAR):] for x in envs if x.startswith(PLANAR)]) if isinstance(envs, list) and all(
            isinstance(x, str) for x in envs) else None
        if envs is None or (planes is not None and all(x in basic or x.startswith(PLANAR) for x in envs) and len(set(envs)) == len(envs)):
            for v, var in self.v_envs.items():
                var.set(v in (envs or []))
            self.f_planes.set_text(planes or "")
            self._env_custom = False
        else:
            for var in self.v_envs.values():
                var.set(False)
            self.f_planes.set_custom()
            self._env_custom = True

        ac = e.get("ac")
        ac0 = ac[0] if isinstance(ac, list) and len(ac) == 1 else None
        if isinstance(ac0, int) and not isinstance(ac0, bool):
            self.f_ac.set_text(ac0)
            self.f_ac_from.set_text("")
        elif (isinstance(ac0, dict) and set(ac0) <= {"ac", "from"} and isinstance(ac0.get("ac"), int)
              and comma_list_to_text(ac0.get("from")) is not None):
            self.f_ac.set_text(ac0["ac"])
            self.f_ac_from.set_text(comma_list_to_text(ac0.get("from")))
        else:
            self.f_ac.set_custom()
            self.f_ac_from.set_custom()

        hp = e.get("hp")
        if isinstance(hp, dict) and set(hp) <= {"average", "formula"} and isinstance(hp.get("average"), int) and isinstance(hp.get("formula", ""), str):
            self.f_hp.set_text(hp["average"])
            self.f_hp_formula.set_text(hp.get("formula", ""))
            self.f_hp_special.set_text("")
        elif isinstance(hp, dict) and set(hp) == {"special"} and isinstance(hp["special"], str) and hp["special"] == hp["special"].strip() and hp["special"]:
            self.f_hp.set_text("")
            self.f_hp_formula.set_text("")
            self.f_hp_special.set_text(hp["special"])
        else:
            self.f_hp.set_custom()
            self.f_hp_formula.set_custom()
            self.f_hp_special.set_custom()

        speed = e.get("speed")
        if (isinstance(speed, dict) and set(speed) <= set(SPEEDS) | {"canHover"} and speed.get("canHover", True) is True
                and all(speed_to_text(speed[k]) is not None for k in SPEEDS if k in speed)):
            for key, field in self.f_speeds.items():
                field.set_text(speed_to_text(speed.get(key)) if key in speed else "")
            self.v_hover.set(bool(speed.get("canHover")))
            self._speed_custom = False
        else:
            for field in self.f_speeds.values():
                field.set_custom()
            self.v_hover.set(False)
            self._speed_custom = True
        self.chk_hover.state(["disabled"] if self._speed_custom else ["!disabled"])

        for ab in ABILITIES:
            val = e.get(ab)
            if isinstance(val, int) and not isinstance(val, bool):
                self.f_scores[ab].set_text(val)
            elif val is None:
                self.f_scores[ab].set_text("")
            else:
                self.f_scores[ab].set_custom()
        save = e.get("save")
        if save is None or (isinstance(save, dict) and set(save) <= set(ABILITIES) and all(isinstance(v, str) and re.fullmatch(r"[+-]\d+", v) for v in save.values())):
            for ab in ABILITIES:
                self.f_saves[ab].set_text((save or {}).get(ab, ""))
        else:
            for ab in ABILITIES:
                self.f_saves[ab].set_custom()

        skill = e.get("skill")
        if skill is None:
            self.f_skills.set_text("")
        elif isinstance(skill, dict) and all(isinstance(k, str) and "," not in k and k == k.lower().strip() and isinstance(v, str)
                                             and re.fullmatch(r"[+-]\d+", v) for k, v in skill.items()):
            self.f_skills.set_text(", ".join(f"{k} {v}" for k, v in skill.items()))
        else:
            self.f_skills.set_custom()

        for field, key in ((self.f_senses, "senses"), (self.f_languages, "languages"), (self.f_resist, "resist"), (self.f_immune, "immune"),
                           (self.f_vuln, "vulnerable"), (self.f_cond, "conditionImmune")):
            val = e.get(key)
            if key == "resist" and isinstance(val, list):
                val = [r for r in val if not is_nonmagical_resist(r)]
            text = comma_list_to_text(val)
            if text is None:
                field.set_custom()
            else:
                field.set_text(text)
        self.v_nonmagical.set(any(is_nonmagical_resist(r) for r in _as_list(e.get("resist"))))
        self.cb_nonmagical.state(["disabled"] if self.f_resist.custom else ["!disabled"])
        passive = e.get("passive")
        if passive is None or (isinstance(passive, int) and not isinstance(passive, bool)):
            self.f_passive.set_text(fmt_num(passive))
        else:
            self.f_passive.set_custom()

        self.features.load(e)

    def _dump(self, out):
        self._dump_token(out)
        size = self.c_size.get_value()
        if size is not CUSTOM:
            out["size"] = [size]

        typ, tags = self.c_type.get_value(), self.f_tags.get_text()
        if typ is not CUSTOM:
            tags = [] if tags is CUSTOM else text_to_comma_list(tags)
            orig_type = self.orig.get("type")
            if tags:
                out["type"] = {**orig_type, "type": typ, "tags": tags} if isinstance(orig_type, dict) else {"type": typ, "tags": tags}
            elif isinstance(orig_type, dict) and set(orig_type) == {"type"}:
                out["type"] = {"type": typ}
            else:
                out["type"] = typ

        val = self.c_align.get_value()
        if val is not CUSTOM:
            out["alignment"] = val
        cr, lair = self.c_cr.get_value(), self.c_cr_lair.get_value()
        if cr is not CUSTOM and lair is not CUSTOM:
            if lair is not None and cr is None:
                raise FormError("A creature with a lair CR needs a normal CR too.")
            set_or_pop(out, "cr", {"cr": cr, "lair": lair} if lair is not None else cr)

        if not self._env_custom:
            envs = [v for v, var in self.v_envs.items() if var.get()]
            envs += [PLANAR + x.lower() for x in text_to_comma_list(self.f_planes.get_text())]
            orig = self.orig.get("environment")
            if isinstance(orig, list) and sorted(orig) == sorted(envs):
                envs = orig  # keep the original order
            set_or_pop(out, "environment", envs)

        ac = self.f_ac.get_text()
        if ac is not CUSTOM:
            n = parse_num(ac, "Armor Class", required=True, integer=True)
            src = text_to_comma_list(self.f_ac_from.get_text() or "")
            out["ac"] = [{"ac": n, "from": src}] if src else [n]

        hp, special = self.f_hp.get_text(), self.f_hp_special.get_text()
        if hp is not CUSTOM and special:
            if hp or self.f_hp_formula.get_text():
                raise FormError("Hit Points: fill in either the number and formula, or the special text, not both.")
            out["hp"] = {"special": special}
        elif hp is not CUSTOM:
            h = {"average": parse_num(hp, "Hit Points", required=True, integer=True)}
            formula = self.f_hp_formula.get_text()
            if formula:
                h["formula"] = formula
            out["hp"] = h

        if not self._speed_custom:
            speed = {}
            for key, field in self.f_speeds.items():
                val = text_to_speed(field.get_text(), f"{key.title()} speed")
                if val is not None:
                    speed[key] = val
            if self.v_hover.get():
                speed["canHover"] = True
            out["speed"] = speed

        for ab in ABILITIES:
            val = self.f_scores[ab].get_text()
            if val is not CUSTOM:
                set_or_pop(out, ab, parse_num(val, ab.upper(), integer=True))
        if not self.f_saves["str"].custom:
            save = {}
            for ab in ABILITIES:
                val = self.f_saves[ab].get_text()
                if val:
                    if not re.fullmatch(r"[+-]\d+", val):
                        raise FormError(f"{ab.upper()} save must look like +5 or -1 (got \"{val}\").")
                    save[ab] = val
            set_or_pop(out, "save", save)

        skills = self.f_skills.get_text()
        if skills is not CUSTOM:
            skill = {}
            for part in text_to_comma_list(skills):
                m = re.fullmatch(r"(.+?)\s+([+-]\d+)", part)
                if not m:
                    raise FormError(f"Skills: \"{part}\" should look like \"perception +5\".")
                skill[m.group(1).strip().lower()] = m.group(2)
            set_or_pop(out, "skill", skill)

        for field, key in ((self.f_senses, "senses"), (self.f_languages, "languages"), (self.f_resist, "resist"), (self.f_immune, "immune"),
                           (self.f_vuln, "vulnerable"), (self.f_cond, "conditionImmune")):
            val = field.get_text()
            if val is CUSTOM:
                continue
            lst = text_to_comma_list(val)
            if key == "resist":
                old = _as_list(self.orig.get("resist"))
                ticked = [r for r in old if is_nonmagical_resist(r)]
                if self.v_nonmagical.get() == bool(ticked) and lst == [r for r in old if not is_nonmagical_resist(r)]:
                    continue  # unchanged: keep the original order
                if self.v_nonmagical.get():
                    lst += ticked or [copy.deepcopy(NONMAGICAL_RESIST)]
            set_or_pop(out, key, lst)
        passive = self.f_passive.get_text()
        if passive is not CUSTOM:
            set_or_pop(out, "passive", parse_num(passive, "Passive Perception", integer=True))

        self.features.dump_into(out)

# endregion


# region Types

class TypeInfo:
    def __init__(self, label, plural, form, template, info=None):
        self.label, self.plural, self.form, self.template, self.info = label, plural, form, template, info


def _spell_info(e):
    level = e.get("level")
    school = dict(SPELL_SCHOOLS).get(e.get("school"), "")
    return f"{'Cantrip' if level == 0 else f'Level {level}'} · {school}" if isinstance(level, int) else school


def _monster_info(e):
    if copy_base(e):
        return f"based on {copy_base(e)[0]}"
    cr = e.get("cr")
    cr = cr.get("cr") if isinstance(cr, dict) else cr
    return f"CR {cr}" if cr else ""


def _named(name, **extra):
    return lambda src: {"name": name, "source": src, **copy.deepcopy(extra)}


def _new_class(src):
    return {
        "name": "New Class", "source": src, "hd": {"number": 1, "faces": 8}, "proficiency": ["str", "con"],
        "startingProficiencies": {"armor": ["light"], "weapons": ["simple"], "skills": [{"choose": {"from": ["athletics", "history", "insight", "survival"], "count": 2}}]},
        "subclassTitle": "Path",
        "_features": [
            {"name": "First Feature", "level": 1, "entries": ["Describe the feature."]},
            {"name": "Path", "level": 3, "entries": ["At 3rd level, you choose a path. Your choice grants you features at 3rd level and again later."],
             "_gainSubclassFeature": True},
        ],
    }


def _new_subclass(src):
    """A new subclass belongs to the book's first class, else to any custom class, else to the PHB Fighter."""
    classes = known_classes()
    parent = (next((c for c in classes if c[1] == src), None) or next((c for c in classes if c[2]), None)
              or next((c for c in classes if c[:2] == ("Fighter", "PHB")), None))
    ent = {"name": "New Subclass", "shortName": "New Subclass", "source": src}
    level = 3
    if parent:
        ent["className"], ent["classSource"] = parent[0], parent[1]
        level = parent[3][0] if parent[3] else 3
    ent["_features"] = [{"name": "New Subclass", "level": level, "entries": ["Describe the subclass and what it gives at this level."]}]
    return ent


def _new_subrace(src):
    """A new subrace belongs to the book's first race, else to any custom race, else to the PHB Elf."""
    races = known_races()
    parent = (next((r for r in races if r[1] == src), None) or next((r for r in races if r[2]), None)
              or next((r for r in races if r[:2] == ("Elf", "PHB")), None))
    ent = {"name": "New Subrace", "source": src}
    if parent:
        ent["raceName"], ent["raceSource"] = parent[0], parent[1]
    ent["entries"] = [{"type": "entries", "name": "New Trait", "entries": ["Describe the trait."]}]
    return ent


TYPES = {
    "spell": TypeInfo("Spell", "Spells", SpellForm, _named(
        "New Spell", level=1, school="V", time=[{"number": 1, "unit": "action"}], range={"type": "point", "distance": {"type": "feet", "amount": 60}},
        components={"v": True, "s": True}, duration=[{"type": "instant"}], entries=["Describe what the spell does."]), _spell_info),
    "item": TypeInfo("Item", "Items", ItemForm, _named(
        "New Item", rarity="common", wondrous=True, entries=["Describe what the item does."]), lambda e: str(e.get("rarity", "")).title()),
    "itemProperty": TypeInfo("Item property", "Item properties", ItemPropertyForm, lambda src: {
        "name": "New Property", "abbreviation": "NP", "source": src,
        "entries": [{"type": "entries", "name": "New Property", "entries": ["Describe what the property does."]}]}, lambda e: e.get("abbreviation", "")),
    "monster": TypeInfo("Creature", "Creatures", MonsterForm, _named(
        "New Creature", size=["M"], type="humanoid", alignment=["N"], ac=[12], hp={"average": 11, "formula": "2d8 + 2"}, speed={"walk": 30},
        str=10, dex=12, con=12, int=10, wis=10, cha=10, passive=10, languages=["Common"], cr="1/4",
        action=[{"name": "Club", "entries": ["{@atk mw} {@hit 2} to hit, reach 5 ft., one target. {@h}3 ({@damage 1d4}) bludgeoning damage."]}]),
        _monster_info),
    "feat": TypeInfo("Feat", "Feats", GenericForm, _named("New Feat", entries=["Describe the feat."])),
    "background": TypeInfo("Background", "Backgrounds", GenericForm, _named("New Background", entries=["Describe the background."])),
    "race": TypeInfo("Race", "Races", GenericForm, _named("New Race", size=["M"], speed=30, entries=["Describe the race."])),
    "subrace": TypeInfo("Subrace", "Subraces", SubraceForm, _new_subrace, lambda e: e.get("raceName", "")),
    "class": TypeInfo("Class", "Classes", ClassForm, _new_class, lambda e: f"d{e['hd']['faces']}" if isinstance(e.get("hd"), dict) and "faces" in e["hd"] else ""),
    "subclass": TypeInfo("Subclass", "Subclasses", SubclassForm, _new_subclass, lambda e: e.get("className", "")),
    "optionalfeature": TypeInfo("Optional feature", "Optional features", GenericForm, _named(
        "New Optional Feature", featureType=["OTH"], entries=["Describe the feature."])),
    "condition": TypeInfo("Condition", "Conditions", GenericForm, _named("New Condition", entries=["Describe the condition."])),
    "disease": TypeInfo("Disease", "Diseases", GenericForm, _named("New Disease", entries=["Describe the disease."])),
    "reward": TypeInfo("Supernatural gift", "Supernatural gifts", GenericForm, _named("New Blessing", type="Blessing", entries=["Describe the gift."])),
    "deity": TypeInfo("Deity", "Deities", GenericForm, _named("New Deity", pantheon="Faleria", alignment=["N"], domains=["Knowledge"], entries=["Describe the deity."])),
    "variantrule": TypeInfo("Rule", "Rules", GenericForm, _named("New Rule", entries=["Describe the rule."])),
    "trap": TypeInfo("Trap", "Traps", GenericForm, _named("New Trap", trapHazType="MECH", entries=["Describe the trap."])),
    "hazard": TypeInfo("Hazard", "Hazards", GenericForm, _named("New Hazard", trapHazType="ENV", entries=["Describe the hazard."])),
    "object": TypeInfo("Object", "Objects", GenericForm, _named(
        "New Object", size=["M"], objectType="GEN", ac=15, hp=20, immune=["poison", "psychic"], entries=["Describe the object."])),
}
MAIN_TYPES = ["spell", "item", "monster"]


def type_label(prop, plural=False):
    info = TYPES.get(prop)
    if info:
        return info.plural if plural else info.label
    if prop in EXTRA_LABELS:
        return EXTRA_LABELS[prop][1 if plural else 0]
    return prop[:1].upper() + prop[1:]


def guess_prop(ent):
    if "school" in ent and "level" in ent:
        return "spell"
    if "cr" in ent or ("hp" in ent and "str" in ent):
        return "monster"
    if any(k in ent for k in ("rarity", "wondrous", "reqAttune", "weaponCategory")):
        return "item"
    if "featureType" in ent:
        return "optionalfeature"
    if "pantheon" in ent:
        return "deity"
    if "raceName" in ent and "raceSource" in ent:
        return "subrace"
    if "trapHazType" in ent:
        return "hazard" if ent["trapHazType"] in ("ENV", "HAZ", "WTH", "WLD") else "trap"
    if "abbreviation" in ent and "entries" in ent:
        return "itemProperty"
    return None

# endregion


# region Data model

# --- "+1" / "+2" / "+3" versions of an item ---

BONUS_LEVELS = (1, 2, 3)
BONUS_KEYS = ("bonusWeapon", "bonusAc", "bonusSpellAttack", "bonusSpellSaveDc")
BONUS_TEXT = {
    ("bonusWeapon",): "You have a +{n} bonus to attack and damage rolls made with this {what}.",
    ("bonusAc",): "You have a +{n} bonus to AC while {wearing} this {what}.",
    ("bonusSpellAttack", "bonusSpellSaveDc"): "While holding or wearing this item, you have a +{n} bonus to spell attack rolls and spell save DC.",
}
# An existing "+1 bonus to attack rolls..." in the text, which a higher version raises instead of adding a second sentence
BONUS_IN_TEXT = r"\+{n}(?= bonus to (?:the )?(?:attack|damage|weapon attack|spell attack|spell save|AC\b|armor class|\{{@variantrule armor class))"
RARITY_STEPS = ["common", "uncommon", "rare", "very rare", "legendary"]


def split_bonus_name(name):
    """"+1 Flail" or "Flail +1" -> (1, "Flail"); no bonus in the name -> (0, name)."""
    m = re.fullmatch(r"\+(\d)\s+(.+)", name) or re.fullmatch(r"(.+?)\s+\+(\d)", name)
    if not m:
        return 0, name
    a, b = m.groups()
    return (int(a), b) if a.isdigit() and name.startswith("+") else (int(b), a)


def bonus_name(name, n):
    """The name of the +n version, in the style of `name` ("Flail +1" -> "Flail +2", else "+2 Flail"). n = 0: the plain item."""
    cur, base = split_bonus_name(name)
    if not n:
        return base
    return f"{base} +{n}" if cur and not name.startswith("+") else f"+{n} {base}"


def _item_bonus(ent, key):
    m = re.fullmatch(r"\+(\d)", str(ent.get(key, "")))
    return int(m.group(1)) if m else 0


def item_bonus_keys(ent):
    """The fields a +n bonus goes into: weapons -> attack and damage, armor and shields -> AC, others -> spell attacks and save DC."""
    typ = str(ent.get("type") or "").split("|")[0]
    if typ in ITEM_ARMORS:
        return ("bonusAc",)
    if typ in ITEM_WEAPONS or typ in ("A", "AF") or ent.get("weaponCategory") or ent.get("dmg1"):
        return ("bonusWeapon",)
    present = tuple(k for k in BONUS_KEYS if _item_bonus(ent, k))
    return present or ("bonusSpellAttack", "bonusSpellSaveDc")


def item_bonus(ent):
    """The magic bonus an item already has (from its bonus field or its name), 0 if none."""
    return max([split_bonus_name(str(ent.get("name", "")))[0]] + [_item_bonus(ent, k) for k in item_bonus_keys(ent)])


def _raise_bonus(val, cur, n):
    """(entries with "+cur bonus to attack / AC / spells" raised to +n, how many were raised)."""
    if isinstance(val, str):
        return re.subn(BONUS_IN_TEXT.format(n=cur), f"+{n}", val, flags=re.I)
    if isinstance(val, list):
        pairs = [_raise_bonus(v, cur, n) for v in val]
        return [v for v, _ in pairs], sum(c for _, c in pairs)
    if isinstance(val, dict):
        pairs = {k: _raise_bonus(v, cur, n) for k, v in val.items()}
        return {k: v for k, (v, _) in pairs.items()}, sum(c for _, c in pairs.values())
    return val, 0


def make_bonus_version(ent, n):
    """The +n version of an item: name, bonus fields, rarity (one step up per +1) and the sentence that says so. No price."""
    cur, keys = item_bonus(ent), item_bonus_keys(ent)
    out = copy.deepcopy(ent)
    out["name"] = bonus_name(str(ent.get("name", "")), n)
    out.pop("value", None)
    for key in keys + tuple(k for k in BONUS_KEYS if cur and _item_bonus(ent, k) == cur):
        out[key] = f"+{n}"
    rarity = ent.get("rarity", "none")
    rarity = "common" if rarity == "none" else rarity  # a mundane Flail counts as common: its +1 is uncommon
    if rarity in RARITY_STEPS:  # artifacts, "varies", ... keep theirs
        out["rarity"] = RARITY_STEPS[min(RARITY_STEPS.index(rarity) + n - cur, len(RARITY_STEPS) - 1)]
    entries, raised = _raise_bonus(out.get("entries", []), cur, n) if cur else (out.get("entries", []), 0)
    if not raised and keys in BONUS_TEXT:
        typ = str(ent.get("type") or "").split("|")[0]
        what = ("piece of magic ammunition" if typ in ("A", "AF") else "magic weapon" if keys == ("bonusWeapon",) else
                "shield" if typ == "S" else "armor")
        entries = [BONUS_TEXT[keys].format(n=n, what=what, wearing="holding" if typ == "S" else "wearing")] + entries
    out["entries"] = entries
    return out


def bonus_versions(book, ent):
    """{n: index} of the +1 / +2 / +3 versions of an item that the book has."""
    name = str(ent.get("name", ""))
    found = {}
    for n in BONUS_LEVELS:
        base = split_bonus_name(name)[1]
        for candidate in (f"+{n} {base}", f"{base} +{n}"):
            i = book.find("item", candidate)
            if i is not None and candidate.lower() != name.lower():
                found.setdefault(n, i)
    return found


def is_bonus_root(book, ent):
    """True if the +n versions come from this item: it is the plain one, or the lowest one in the book."""
    cur, base = split_bonus_name(str(ent.get("name", "")))
    return not cur or (book.find("item", base) is None and not any(n < cur for n in bonus_versions(book, ent)))


class Book:
    """One custom book file: homebrew/<ID>.json."""

    def __init__(self, path):
        self.path = path
        self.data = read_json(path)
        if not isinstance(self.data, dict) or not self.data.get("_meta", {}).get("sources"):
            raise ValueError(f"{path.name} is not a valid homebrew file (no _meta.sources).")
        src = self.data["_meta"]["sources"][0]
        self.id = src["json"]
        self.name = src.get("full", self.id)

    def props(self):
        return [k for k, v in self.data.items() if not k.startswith("_") and isinstance(v, list)]

    def items(self, prop):
        return self.data.setdefault(prop, [])

    def find(self, prop, name, exclude_index=None, parent=None):
        """
        Index of the entry with this name and this book's source, or None.
        Subraces are told apart by their race too (`parent` = raceName): "High" can be an Elf and a Dwarf subrace.
        """
        low = name.lower()
        for i, e in enumerate(self.data.get(prop, [])):
            if i != exclude_index and isinstance(e, dict) and str(e.get("name", "")).lower() == low and e.get("source", self.id) == self.id:
                if prop == "subrace" and str(e.get("raceName", "")).lower() != str(parent or "").lower():
                    continue
                return i
        return None

    def unique_name(self, prop, name, parent=None):
        if self.find(prop, name, parent=parent) is None:
            return name
        i = 2
        while self.find(prop, f"{name} {i}", parent=parent) is not None:
            i += 1
        return f"{name} {i}"

    def save(self):
        for prop in self.props():
            if not self.data[prop]:
                del self.data[prop]
        update_copy_meta(self)
        self.data["_meta"]["dateLastModified"] = int(time.time())
        write_json(self.path, self.data)


def list_books():
    index = read_json(BREW_INDEX_PATH, {}) or {}
    books, errors = [], []
    for filename in index.get("toImport", []):
        try:
            books.append(Book(BREW_DIR / filename))
        except Exception as ex:  # noqa: BLE001 - show any broken file to the user, don't crash
            errors.append(f"{filename}: {ex}")
    return books, errors


# --- Classes and subclasses: their features are separate, linked entries ---
#
# A class lists its features as references ("Name|Class|ClassSource|level[|source]") and the features themselves are
# `classFeature` entries; a subclass works the same way with `subclassFeature`. The editor shows a class or subclass with
# its features inside, under "_features" (the class's "subclass chosen here" mark is "_gainSubclassFeature" on a feature).
# `split_features` turns that back into the entity (with rebuilt references) plus the feature entries.

FEATURE_OF = {"class": "classFeature", "subclass": "subclassFeature"}
FEATURE_REFS = {"class": "classFeatures", "subclass": "subclassFeatures"}


def _ref_uid(ref, fprop):
    return ref if isinstance(ref, str) else ref.get(fprop) if isinstance(ref, dict) else None


def _uid_key(prop, uid):
    """Identity of a feature reference, lower-cased, with the site's defaults (PHB) filled in."""
    parts = [p.strip().lower() for p in str(uid).split("|")]
    if prop == "class":
        name, cls, cls_src, level, src = (parts + [""] * 5)[:5]
        cls_src = cls_src or "phb"
        return name, cls, cls_src, level, src or cls_src
    name, cls, cls_src, short, sc_src, level, src = (parts + [""] * 7)[:7]
    cls_src, sc_src = cls_src or "phb", sc_src or "phb"
    return name, cls, cls_src, short, sc_src, level, src or sc_src


def _feature_key(prop, f):
    level = str(f.get("level", ""))
    if prop == "class":
        cls_src = str(f.get("classSource", "")).lower()
        return (str(f.get("name", "")).lower(), str(f.get("className", "")).lower(), cls_src, level,
                str(f.get("source", "")).lower() or cls_src)
    sc_src = str(f.get("subclassSource", "")).lower()
    return (str(f.get("name", "")).lower(), str(f.get("className", "")).lower(), str(f.get("classSource", "")).lower(),
            str(f.get("subclassShortName", "")).lower(), sc_src, level, str(f.get("source", "")).lower() or sc_src)


def _feature_uid(prop, f):
    if prop == "class":
        uid = f"{f['name']}|{f['className']}|{f['classSource']}|{f['level']}"
        return uid + (f"|{f['source']}" if f.get("source") and f["source"] != f["classSource"] else "")
    uid = f"{f['name']}|{f['className']}|{f['classSource']}|{f['subclassShortName']}|{f['subclassSource']}|{f['level']}"
    return uid + (f"|{f['source']}" if f.get("source") and f["source"] != f["subclassSource"] else "")


def owns_feature(prop, ent, f, default_source=""):
    """True if feature `f` belongs to class/subclass `ent`."""
    if not isinstance(f, dict):
        return False
    src = str(ent.get("source") or default_source).lower()
    if prop == "class":
        return (f.get("className") == ent.get("name") and str(f.get("classSource", "PHB")).lower() == src)
    return (f.get("className") == ent.get("className") and str(f.get("classSource", "PHB")).lower() == str(ent.get("classSource", "PHB")).lower()
            and f.get("subclassShortName") == ent.get("shortName") and str(f.get("subclassSource", "PHB")).lower() == src)


def _nested_feature_keys(prop, feats):
    """Features referenced from inside other features (e.g. a subclass's intro feature lists the others)."""
    fprop = FEATURE_OF[prop]
    ref_type = "refClassFeature" if prop == "class" else "refSubclassFeature"
    out = set()

    def walk(node):
        if isinstance(node, dict):
            if node.get("type") == ref_type and node.get(fprop):
                out.add(_uid_key(prop, node[fprop]))
            for v in node.values():
                walk(v)
        elif isinstance(node, list):
            for v in node:
                walk(v)
    for f in feats:
        walk(f.get("entries"))
    return out


def join_features(prop, ent, pool, default_source=""):
    """A copy of a class/subclass with its features under "_features" (in reference order, by level)."""
    ent = copy.deepcopy(ent)
    if prop not in FEATURE_OF or "_copy" in ent:
        return ent
    fprop = FEATURE_OF[prop]
    refs = ent.get(FEATURE_REFS[prop]) if isinstance(ent.get(FEATURE_REFS[prop]), list) else []
    order = {}
    gain = set()
    for i, ref in enumerate(refs):
        uid = _ref_uid(ref, fprop)
        if uid:
            key = _uid_key(prop, uid)
            order.setdefault(key, i)
            if isinstance(ref, dict) and ref.get("gainSubclassFeature"):
                gain.add(key)
    feats = [copy.deepcopy(f) for f in pool(fprop) if owns_feature(prop, ent, f, default_source)]
    nested = _nested_feature_keys(prop, feats)
    for f in feats:
        if _feature_key(prop, f) in gain:
            f["_gainSubclassFeature"] = True

    def sort_key(ix_f):
        i, f = ix_f
        key = _feature_key(prop, f)
        level = f.get("level") if isinstance(f.get("level"), int) else 99
        return level, order.get(key, len(refs) + (0 if key in nested else 1)), i
    ent["_features"] = [f for _, f in sorted(enumerate(feats), key=sort_key)]
    return ent


def split_features(prop, ent, default_source=""):
    """(entity with rebuilt feature references, [feature entries]); the features are None if the entity has no "_features"."""
    ent = copy.deepcopy(ent)
    feats = ent.pop("_features", None)
    if prop not in FEATURE_OF or not isinstance(feats, list):
        return ent, None
    fprop = FEATURE_OF[prop]
    src = ent.get("source") or default_source
    old_refs = {}
    for ref in ent.get(FEATURE_REFS[prop]) or []:
        uid = _ref_uid(ref, fprop)
        if uid:
            old_refs.setdefault(_uid_key(prop, uid), ref)
    n_id = 2 if prop == "class" else 4
    own_ids = {_feature_key(prop, f)[1:1 + n_id] for f in feats if isinstance(f, dict)}  # as loaded, before a rename
    out = []
    for f in feats:
        f = copy.deepcopy(f)
        gain = bool(f.pop("_gainSubclassFeature", False))
        if prop == "class":
            f["className"], f["classSource"] = ent.get("name"), src
        else:
            f["className"], f["classSource"] = ent.get("className"), ent.get("classSource")
            f["subclassShortName"], f["subclassSource"] = ent.get("shortName"), src
        f.setdefault("source", src)
        out.append((f, gain))
    out.sort(key=lambda fg: fg[0].get("level") if isinstance(fg[0].get("level"), int) else 99)
    nested = _nested_feature_keys(prop, [f for f, _ in out])
    refs = []
    for f, gain in out:
        key = _feature_key(prop, f)
        if key in nested:
            continue
        ref = old_refs.get(key)
        if ref is None or (isinstance(ref, dict) and bool(ref.get("gainSubclassFeature"))) != gain:
            uid = _feature_uid(prop, f)
            ref = {fprop: uid, "gainSubclassFeature": True} if gain else uid
        refs.append(ref)
    # References to features of another class/subclass (borrowed, e.g. a reprint reusing the original's) stay where they were
    own_ids.add(((str(ent.get("name", "")).lower(), str(src).lower()) if prop == "class" else
                 (str(ent.get("className", "")).lower(), str(ent.get("classSource") or "PHB").lower(), str(ent.get("shortName", "")).lower(),
                  str(src).lower())))
    for i, ref in enumerate(ent.get(FEATURE_REFS[prop]) or []):
        uid = _ref_uid(ref, fprop)
        if uid and _uid_key(prop, uid)[1:1 + n_id] not in own_ids:
            refs.insert(min(i, len(refs)), ref)
    ent[FEATURE_REFS[prop]] = refs
    return ent, [f for f, _ in out]


def put_entity(book, prop, index, ent, old=None):
    """
    Store an entity in a book: replace entry `index` (None = append), writing a class's/subclass's features to their own
    list and removing the ones it had before (`old`: the entity as it was, if it was renamed). Returns the index. Doesn't save.
    """
    main, feats = split_features(prop, ent, book.id)
    if feats is not None:
        fprop = FEATURE_OF[prop]
        owners = [main] + ([split_features(prop, old, book.id)[0]] if old else [])
        book.data[fprop] = [f for f in book.data.get(fprop, []) if not any(owns_feature(prop, o, f, book.id) for o in owners)] + feats
    items = book.items(prop)
    if index is None:
        items.append(main)
        return len(items) - 1
    items[index] = main
    return index


def remove_entity(book, prop, index):
    """Delete an entry, and a class's/subclass's features with it. Doesn't save."""
    ent = book.data[prop].pop(index)
    if prop in FEATURE_OF and isinstance(ent, dict):
        fprop = FEATURE_OF[prop]
        book.data[fprop] = [f for f in book.data.get(fprop, []) if not owns_feature(prop, ent, f, book.id)]
    return ent


_OFFICIAL_CLASSES = None


def _subclass_levels(cls):
    levels = []
    for ref in cls.get("classFeatures") or []:
        if isinstance(ref, dict) and ref.get("gainSubclassFeature"):
            level = _uid_key("class", ref.get("classFeature", ""))[3]
            if level.isdigit():
                levels.append(int(level))
    return levels


def known_classes():
    """[(name, source, is_custom, [levels where the subclass gains features])]: your books' classes first, then the official ones."""
    global _OFFICIAL_CLASSES
    if _OFFICIAL_CLASSES is None:
        found = {}
        for path in sorted((DATA_DIR / "class").glob("class-*.json")):
            for c in (read_json(path, {}) or {}).get("class", []):
                if isinstance(c, dict) and c.get("name") and c.get("source") and not c.get("isSidekick"):
                    found[(c["name"], c["source"])] = _subclass_levels(c)
        _OFFICIAL_CLASSES = sorted(((n, s, False, lv) for (n, s), lv in found.items()), key=lambda c: (c[0].lower(), c[1]))
    custom = []
    for book in list_books()[0]:
        for c in book.data.get("class", []):
            if isinstance(c, dict) and c.get("name"):
                custom.append((c["name"], c.get("source", book.id), True, _subclass_levels(c)))
    return sorted(custom, key=lambda c: c[0].lower()) + _OFFICIAL_CLASSES


def class_options():
    """(value, label) pairs for a class dropdown; the value is (className, classSource)."""
    return [((n, s), f"{n} ({s}{', yours' if custom else ''})") for n, s, custom, _ in known_classes()]


_OFFICIAL_RACES = None


def known_races():
    """[(name, source, is_custom)] of every race a subrace can belong to: your books' races first, then the official ones."""
    global _OFFICIAL_RACES
    if _OFFICIAL_RACES is None:
        data = read_json(DATA_DIR / "races.json", {}) or {}
        _OFFICIAL_RACES = sorted({(r["name"], r["source"]) for r in data.get("race", []) if r.get("name") and r.get("source")},
                                 key=lambda r: (r[0].lower(), r[1]))
    custom = []
    for book in list_books()[0]:
        custom += sorted({(r["name"], r.get("source", book.id)) for r in book.data.get("race", []) if isinstance(r, dict) and r.get("name")},
                         key=lambda r: r[0].lower())
    return [(n, s, True) for n, s in custom] + [(n, s, False) for n, s in _OFFICIAL_RACES]


def race_options():
    """(value, label) pairs for a race dropdown; the value is (raceName, raceSource)."""
    return [((n, s), f"{n} ({s}{', yours' if custom else ''})") for n, s, custom in known_races()]


# --- Creatures based on another creature ("_copy", see faleria_copy.py) ---

_OFFICIAL_MONSTERS = None
_MONSTER_TEMPLATES = None
COPY_PROPS = {"monster"}  # types whose "_copy" entries the editor builds (and keeps the book's dependencies for)


def official_monsters():
    """{(name, source) in lower case: raw creature} of every official creature."""
    global _OFFICIAL_MONSTERS
    if _OFFICIAL_MONSTERS is None:
        _OFFICIAL_MONSTERS = {}
        for path in sorted((DATA_DIR / "bestiary").glob("bestiary-*.json")):
            for m in (read_json(path, {}) or {}).get("monster", []):
                if isinstance(m, dict) and m.get("name") and m.get("source"):
                    _OFFICIAL_MONSTERS[(m["name"].lower(), m["source"].lower())] = m
    return _OFFICIAL_MONSTERS


def monster_templates():
    global _MONSTER_TEMPLATES
    if _MONSTER_TEMPLATES is None:
        _MONSTER_TEMPLATES = (read_json(DATA_DIR / "bestiary" / "template.json", {}) or {}).get("monsterTemplate", [])
    return _MONSTER_TEMPLATES


class CreatureLookup:
    """Finds a copy's base among your books' creatures and the official ones, and resolves / stores copies."""

    def __init__(self, books=None):
        self.own = {}
        for book in (list_books()[0] if books is None else books):
            for m in book.data.get("monster", []):
                if isinstance(m, dict) and m.get("name"):
                    self.own[(str(m["name"]).lower(), str(m.get("source", book.id)).lower())] = m

    def __call__(self, name, source):
        key = (str(name).lower(), str(source).lower())
        return self.own.get(key) or official_monsters().get(key)

    def resolve(self, ent):
        return fcp.resolve(ent, self, monster_templates())

    def make_copy(self, full, stored):
        return fcp.make_copy(full, stored, self, monster_templates())

    def choices(self):
        """[(name, source, is_yours)] of every creature, yours first."""
        own = sorted(((m["name"], m.get("source", ""), True) for m in self.own.values()), key=lambda c: (c[0].lower(), c[1]))
        off = sorted(((m["name"], m["source"], False) for m in official_monsters().values()), key=lambda c: (c[0].lower(), c[1]))
        return own + off

    def _abilities_of(self, creatures, yours, seen, out):
        for m in creatures:
            if copy_base(m):
                try:
                    m = self.resolve(m)
                except Exception:  # an unsupported copy: offer what it stores itself
                    pass
            for section, _ in MONSTER_SECTIONS:
                blocks = m.get(section)
                if not isinstance(blocks, list):
                    continue
                for block in blocks:
                    if not (isinstance(block, dict) and isinstance(block.get("name"), str) and block["name"].strip()):
                        continue
                    key = (section, json.dumps(block, sort_keys=True, ensure_ascii=False))
                    if key in seen:
                        seen[key]["others"] += 1
                        continue
                    seen[key] = {"section": section, "block": block, "creature": m.get("name", ""),
                                 "source": m.get("source", ""), "yours": yours, "others": 0}
                    out.append(seen[key])

    def abilities(self):
        """Every named trait / action / bonus action / reaction / legendary action of every creature, yours first.
        Dicts {section, block, creature, source, yours, others}; identical blocks are listed once ("others" counts the rest)."""
        global _OFFICIAL_ABILITIES
        own, seen = [], {}
        self._abilities_of(sorted(self.own.values(), key=lambda m: str(m.get("name", "")).lower()), True, seen, own)
        if _OFFICIAL_ABILITIES is None:
            official = CreatureLookup(books=[])
            _OFFICIAL_ABILITIES = []
            official._abilities_of(sorted(official_monsters().values(), key=lambda m: m["name"].lower()), False, {},
                                   _OFFICIAL_ABILITIES)
        return own + [a for a in _OFFICIAL_ABILITIES
                      if (a["section"], json.dumps(a["block"], sort_keys=True, ensure_ascii=False)) not in seen]


_OFFICIAL_ABILITIES = None


def copy_base(ent):
    """(name, source) of the entry this one is based on, or None."""
    c = ent.get("_copy") if isinstance(ent, dict) else None
    return (c.get("name"), c.get("source")) if isinstance(c, dict) else None


def update_copy_meta(book):
    """Copies only work on the site if the book lists their bases' books: `_meta.dependencies` (other books)
    and `_meta.internalCopies` (this book). Adds what is missing; never removes anything."""
    meta = book.data["_meta"]
    for prop in COPY_PROPS:
        bases = {str(b[1]) for b in (copy_base(e) for e in book.data.get(prop, [])) if b and b[1]}
        if any(src.lower() == book.id.lower() for src in bases):
            internal = meta.setdefault("internalCopies", [])
            if prop not in internal:
                internal.append(prop)
        others = sorted(src for src in bases if src.lower() != book.id.lower())
        if others:
            deps = meta.setdefault("dependencies", {}).setdefault(prop, [])
            deps += [src for src in others if src not in deps]


def copies_of(books, prop, name, source):
    """[(book, index)] of the entries (in any book) based on this one."""
    key = (str(name).lower(), str(source).lower())
    return [(b, i) for b in books for i, e in enumerate(b.data.get(prop, []))
            if copy_base(e) and (str(copy_base(e)[0]).lower(), str(copy_base(e)[1]).lower()) == key]


def parse_import(text, prop_choice, book_id, set_source=True):
    """
    Parse pasted / loaded JSON into [(prop, entity)]. Accepts a whole homebrew file, a {prop: [...]} object,
    a list of entities, or a single entity.
    """
    try:
        data = json.loads(text)
    except json.JSONDecodeError as ex:
        raise FormError(f"That isn't valid JSON: {ex.msg} (line {ex.lineno}, column {ex.colno}).") from ex

    pairs = []
    if isinstance(data, dict) and "name" not in data:
        for prop, val in data.items():
            if prop.startswith("_") or not isinstance(val, list):
                continue
            pairs += [(prop, e) for e in val if isinstance(e, dict)]
        if not pairs:
            raise FormError("No entries found. Expected a homebrew file, a list of entries, or a single entry with a \"name\".")
    else:
        ents = data if isinstance(data, list) else [data]
        for e in ents:
            if not isinstance(e, dict) or "name" not in e:
                raise FormError("Every entry needs a \"name\".")
            prop = prop_choice or guess_prop(e)
            if not prop:
                raise FormError(f"Couldn't tell what kind of entry \"{e['name']}\" is. Pick a type in the dropdown.")
            pairs.append((prop, e))

    out = []
    for prop, e in pairs:
        e = copy.deepcopy(e)
        if set_source:
            drop_official_keys(e)
            e["source"] = book_id
        out.append((prop, e))
    return out

# endregion


# region Hidden content (faleria-config.json) and official content (data/)

DATA_DIR = REPO / "data"
SPELL_LOOKUP_PATH = DATA_DIR / "generated" / "gendata-spell-source-lookup.json"

# Fields (besides name and source) the site needs to build an entity's blocklist hash; js/faleria.js builds it.
NO_HIDE_PROPS = {"itemProperty"}  # no page of their own on the site, so no blocklist row
HASH_FIELDS = {
    "deity": ("pantheon",),
    "subclass": ("className", "classSource", "shortName"),
    "classFeature": ("className", "classSource", "level"),
    "subclassFeature": ("className", "classSource", "subclassShortName", "subclassSource", "level"),
}
# Hiding a whole section of these also hides their features (as the site's own blocklist page does)
RELATED_CATEGORIES = {"class": ("classFeature",), "subclass": ("subclassFeature",)}

# Official content listed in the "Official books" tab
OFFICIAL_PROPS = ["spell", "item", "monster", "feat", "background", "race", "subrace", "class", "subclass", "optionalfeature",
                  "condition", "disease", "status", "reward", "deity", "variantrule", "trap", "hazard", "object", "baseitem",
                  "magicvariant", "itemGroup", "psionic", "vehicle", "vehicleUpgrade", "action", "language", "charoption", "cult",
                  "boon", "table", "recipe", "deck", "crochetPattern"]
FEATURE_PROPS = ("classFeature", "subclassFeature")
# These can be hidden, but not copied into a book: each is spread over many linked entries
NO_COPY_PROPS = {"class"}
# Types listed under another type's heading. The data keeps mundane weapons, armor and gear (Dagger, Shield, ...) apart
# as "baseitem"; on the site, and in the list here, they are simply items.
LISTED_UNDER = {"baseitem": "item"}

EXTRA_LABELS = {
    "subrace": ("Subrace", "Subraces"), "class": ("Class", "Classes"), "subclass": ("Subclass", "Subclasses"),
    "status": ("Status", "Statuses"), "baseitem": ("Mundane item", "Mundane items"), "magicvariant": ("Generic magic item", "Generic magic items"),
    "itemGroup": ("Item group", "Item groups"), "psionic": ("Psionic", "Psionics"), "vehicle": ("Vehicle", "Vehicles"),
    "vehicleUpgrade": ("Vehicle upgrade", "Vehicle upgrades"), "action": ("Action", "Actions"), "language": ("Language", "Languages"),
    "charoption": ("Character option", "Character options"), "cult": ("Cult", "Cults"), "boon": ("Boon", "Boons"),
    "table": ("Table", "Tables"), "recipe": ("Recipe", "Recipes"), "deck": ("Deck", "Decks"), "crochetPattern": ("Crochet pattern", "Crochet patterns"),
}
PROP_ORDER = list(TYPES) + [p for p in OFFICIAL_PROPS if p not in TYPES]
for _i, _p in enumerate(("itemGroup", "magicvariant"), PROP_ORDER.index("item") + 1):  # next to the other items
    PROP_ORDER.remove(_p)
    PROP_ORDER.insert(_i, _p)

HIDE_HELP = ("Hidden content stays in the files, but disappears from every page of the site: lists, search, filters and links. "
             "Nothing changes on the live site until you commit and push.")


class Facet:
    """One way to filter a type in the list, e.g. spells by level. `values(pane, ent)` -> the entity's raw values."""

    def __init__(self, label, values, labels=None, sort=None):
        self.label, self.values = label, values
        self.labels = labels or {}
        self.sort = sort or (lambda v: str(self.label_of(v)).lower())

    def label_of(self, value):
        return self.labels.get(value, value if not isinstance(value, str) else value[:1].upper() + value[1:])


def _as_list(v):
    return v if isinstance(v, list) else [] if v is None else [v]


def _cr_of(e):
    cr = e.get("cr")
    cr = cr.get("cr") if isinstance(cr, dict) else cr
    return [str(cr)] if cr is not None else []


def _cr_sort(v):
    try:
        num, _, den = v.partition("/")
        return float(num) / float(den or 1)
    except ValueError:
        return 999.0


def _creature_types(e):
    t = e.get("type")
    t = t.get("type") if isinstance(t, dict) else t
    if isinstance(t, dict):
        return [str(x) for x in t.get("choose", [])]
    return [str(t)] if t else []


ITEM_EXTRA_TYPES = {"$A": "Art object", "$G": "Gemstone", "$C": "Treasure (coins)", "SPC": "Spelljammer ship", "MNT": "Mount",
                    "TAH": "Tack and harness", "EXP": "Explosive", "SHP": "Ship", "VEH": "Vehicle (land)", "AIR": "Vehicle (air)"}


def _item_kinds(e):
    if e.get("wondrous"):
        return ["Wondrous item"]
    t = str(e.get("type", "")).split("|")[0]
    return [dict(ITEM_CATEGORIES).get(t) or ITEM_EXTRA_TYPES.get(t) or t]


def _item_attune(e):
    return ["Requires attunement" if e.get("reqAttune") else "No attunement"]


RARITY_ORDER = [r for r, _ in ITEM_RARITIES]
SIZE_ORDER = [s for s, _ in SIZES]

FACETS = {
    "spell": [
        Facet("Level", lambda p, e: _as_list(e.get("level")), dict(SPELL_LEVELS), sort=lambda v: v if isinstance(v, int) else 99),
        Facet("School", lambda p, e: _as_list(e.get("school")), dict(SPELL_SCHOOLS)),
        Facet("Class", lambda p, e: sorted({c.get("name") for c in (p.spell_classes(e) or {}).get("fromClassList", []) if c.get("name")})),
    ],
    "item": [
        Facet("Rarity", lambda p, e: [e.get("rarity") or "none"], dict(ITEM_RARITIES),
              sort=lambda v: RARITY_ORDER.index(v) if v in RARITY_ORDER else 99),
        Facet("Kind", lambda p, e: _item_kinds(e), {"": "No type"}),
        Facet("Attunement", lambda p, e: _item_attune(e)),
    ],
    "monster": [
        Facet("CR", lambda p, e: _cr_of(e), sort=_cr_sort),
        Facet("Creature type", lambda p, e: _creature_types(e)),
        Facet("Size", lambda p, e: _as_list(e.get("size")), dict(SIZES), sort=lambda v: SIZE_ORDER.index(v) if v in SIZE_ORDER else 99),
    ],
    "deity": [Facet("Pantheon", lambda p, e: _as_list(e.get("pantheon")))],
    "optionalfeature": [Facet("Feature type", lambda p, e: [str(t) for t in _as_list(e.get("featureType"))])],
    "subclass": [Facet("Class", lambda p, e: _as_list(e.get("className")))],
    "subrace": [Facet("Race", lambda p, e: _as_list(e.get("raceName")))],
    "reward": [Facet("Gift type", lambda p, e: _as_list(e.get("type")))],
    "trap": [Facet("Trap type", lambda p, e: _as_list(e.get("trapHazType")))],
    "hazard": [Facet("Hazard type", lambda p, e: _as_list(e.get("trapHazType")))],
    "variantrule": [Facet("Rule type", lambda p, e: _as_list(e.get("ruleType")))],
}

STATUS_FILTERS = [(None, "Shown and hidden"), ("shown", "Shown only"), ("hidden", "Hidden only")]


def prop_order(prop):
    return (PROP_ORDER.index(prop) if prop in PROP_ORDER else len(PROP_ORDER), prop)


def entity_source(ent, default=""):
    return ent.get("source") or (ent.get("inherits") or {}).get("source") or default


def subrace_name(race_name, name):
    """The name the site gives a subrace once merged into its race, e.g. "Elf (High)" (Renderer.race.getSubraceName)."""
    if not name:
        return race_name
    m = re.match(r"^(.*?)(\(.*?\))$", race_name or "")
    if not m:
        return f"{race_name} ({name})"
    return f"{m.group(1)}({m.group(2)[1:-1]}; {name})"


def display_name(prop, ent):
    if prop == "subrace":
        return subrace_name(ent.get("raceName", ""), ent.get("name"))
    if prop == "subclass" and ent.get("className"):
        return f"{ent.get('name')} ({ent['className']})"
    return str(ent.get("name") or "(unnamed)")


def exclude_row(prop, ent, default_source=""):
    """The faleria-config.json "disabledEntries" row that hides this entity on the site."""
    if prop == "subrace":  # the site lists subraces as races named "Race (Subrace)"
        return {"category": "race", "source": entity_source(ent, ent.get("raceSource") or default_source),
                "name": subrace_name(ent.get("raceName", ""), ent.get("name"))}
    row = {"category": prop, "source": entity_source(ent, default_source), "name": str(ent.get("name", ""))}
    for key in HASH_FIELDS.get(prop, ()):
        if ent.get(key) is not None:
            row[key] = ent[key]
    return row


def section_rows(prop, source):
    """Rows that hide a whole section of a book, or None if it has to be done entry by entry."""
    if prop == "subrace":
        return None
    return [{"category": c, "source": source} for c in (prop, *RELATED_CATEGORIES.get(prop, ()))]


def related_rows(prop, ent, pool, default_source=""):
    """Rows hidden together with an entity: a class's or subclass's features, a race's subraces."""
    name, src = ent.get("name"), entity_source(ent, default_source)
    if prop == "class":
        return [exclude_row("classFeature", f) for f in pool("classFeature") if f.get("className") == name and f.get("classSource") == src]
    if prop == "subclass":
        return [exclude_row("subclassFeature", f) for f in pool("subclassFeature")
                if (f.get("className"), f.get("classSource"), f.get("subclassShortName"), f.get("subclassSource"))
                == (ent.get("className"), ent.get("classSource"), ent.get("shortName"), src)]
    if prop == "race":
        return [exclude_row("subrace", s) for s in pool("subrace") if s.get("name") and s.get("raceName") == name and s.get("raceSource") == src]
    return []


def row_key(row):
    return tuple(sorted((k, str(v).lower()) for k, v in row.items()))


class SiteConfig:
    """
    What is hidden on the site: faleria-config.json "disabledSources" (whole books) and "disabledEntries" (sections and
    single entries). Every change re-reads the file first and only touches what changed, so the Source Manager's
    edits to the same file are kept.
    """

    def __init__(self, path=None):
        self.path = path or CONFIG_PATH
        self._set(read_json(self.path, {}) or {})

    def _set(self, data):
        self.sources = {str(s).lower() for s in data.get("disabledSources", [])}
        self.rows = {row_key(r) for r in data.get("disabledEntries", []) if isinstance(r, dict) and r.get("category") and r.get("source")}

    def reload(self):
        self._set(read_json(self.path, {}) or {})

    def update(self, add_rows=(), remove_rows=(), add_sources=(), remove_sources=()):
        data = read_json(self.path, {}) or {}
        if add_sources or remove_sources:
            drop = {s.lower() for s in (*add_sources, *remove_sources)}
            sources = [s for s in data.get("disabledSources", []) if str(s).lower() not in drop] + list(add_sources)
            data["disabledSources"] = sorted(sources, key=str.lower)
        if add_rows or remove_rows:
            rows = {row_key(r): r for r in data.get("disabledEntries", []) if isinstance(r, dict)}
            for r in remove_rows:
                rows.pop(row_key(r), None)
            for r in add_rows:
                rows[row_key(r)] = r
            data["disabledEntries"] = sorted(rows.values(), key=lambda r: (str(r.get("source")).lower(), str(r.get("category")).lower(),
                                                                         str(r.get("name", "")).lower(), row_key(r)))
        write_json(self.path, data)
        self._set(data)

    def is_source_hidden(self, source):
        return str(source).lower() in self.sources

    def is_row_hidden(self, row):
        return row_key(row) in self.rows

    def is_section_hidden(self, prop, source):
        rows = section_rows(prop, source)
        return bool(rows) and self.is_row_hidden(rows[0])

    def hidden_reason(self, prop, ent, default_source=""):
        """None if shown on the site, else why it's hidden: "book", "section" or "entry"."""
        row = exclude_row(prop, ent, default_source)
        if self.is_source_hidden(row["source"]):
            return "book"
        if self.is_row_hidden({"category": row["category"], "source": row["source"]}):
            return "section"
        if self.is_row_hidden(row):
            return "entry"
        return None


class OfficialIndex:
    """All official content in data/, by source and type (about a second to load)."""

    def __init__(self, data_dir=None):
        data_dir = data_dir or DATA_DIR
        self.content = {}  # source -> {prop: [entity]}
        self._pool = {}  # prop -> [entity], every source (for related rows)
        wanted = set(OFFICIAL_PROPS) | set(FEATURE_PROPS)
        for path in sorted(data_dir.rglob("*.json")):
            parts = path.relative_to(data_dir).parts
            if parts[0] in ("generated", "adventure", "book") or path.name.startswith(("fluff-", "foundry")):
                continue
            try:
                data = read_json(path)
            except (OSError, ValueError):
                continue
            if not isinstance(data, dict):
                continue
            for prop, ents in data.items():
                if prop not in wanted or not isinstance(ents, list):
                    continue
                for e in ents:
                    if not isinstance(e, dict) or "name" not in e or not entity_source(e):
                        continue
                    self._pool.setdefault(prop, []).append(e)
                    if prop not in FEATURE_PROPS:
                        self.content.setdefault(entity_source(e), {}).setdefault(prop, []).append(e)
        names = {s.id: s.name for s in load_official_sources()}
        self.books = sorted(((sid, names.get(sid, sid)) for sid in self.content), key=lambda b: (b[1].lower(), b[0]))
        self._spell_lookup = None
        self._fluff = None

    def pool(self, prop):
        return self._pool.get(prop, [])

    def spell_classes(self, ent):
        """An official spell's class lists. The site keeps them in data/generated, not in the spell itself."""
        if self._spell_lookup is None:
            self._spell_lookup = read_json(SPELL_LOOKUP_PATH, {}) or {}
        info = self._spell_lookup.get(str(ent.get("source", "")).lower(), {}).get(str(ent.get("name", "")).lower())
        if not info:
            return None
        out = {}
        for key, prop in (("class", "fromClassList"), ("classVariant", "fromClassListVariant")):
            for source, by_name in (info.get(key) or {}).items():
                for name, val in by_name.items():
                    base = {"name": name, "source": source}
                    if val is True:
                        out.setdefault(prop, []).append(base)
                    elif isinstance(val, dict):
                        defined = [val["definedInSource"]] if val.get("definedInSource") else val.get("definedInSources") or []
                        for d in defined:
                            out.setdefault(prop, []).append({**base, "definedInSource": d} if d else dict(base))
        for class_source, by_class in (info.get("subclass") or {}).items():
            for class_name, by_source in by_class.items():
                for source, by_short in by_source.items():
                    for short, val in by_short.items():
                        if not isinstance(val, dict):
                            continue
                        for sub in val.get("subSubclasses") or [None]:
                            sc = {"name": val.get("name", short), "shortName": short, "source": source}
                            if sub:
                                sc["subSubclass"] = sub
                            out.setdefault("fromSubclass", []).append({"class": {"name": class_name, "source": class_source}, "subclass": sc})
        return out or None

    def fluff(self, prop, ent):
        """An official entity's "Info"/"Images" content (kept in data/**/fluff-*.json), as {entries, images}, or None."""
        if self._fluff is None:
            self._fluff = {}
            for path in DATA_DIR.rglob("fluff-*.json"):
                if "generated" in path.parts:
                    continue
                for key, items in (read_json(path, {}) or {}).items():
                    if key.endswith("Fluff") and isinstance(items, list):
                        for f in items:
                            if isinstance(f, dict) and f.get("name") and f.get("source"):
                                self._fluff[(key[:-5], f["name"].lower(), f["source"].lower())] = f
        fluff_prop = "race" if prop == "subrace" else prop
        name = display_name(prop, ent) if prop == "subrace" else ent.get("name", "")
        found = self._fluff.get((fluff_prop, str(name).lower(), str(ent.get("source", "")).lower()))
        out = {}
        for _ in range(5):  # follow "_copy" (fluff shared with another entry); the entry's own keys win
            if not found:
                break
            for key in ("entries", "images"):
                if key in found and key not in out:
                    out[key] = copy.deepcopy(found[key])
            ref = found.get("_copy")
            found = self._fluff.get((fluff_prop, str(ref.get("name", "")).lower(), str(ref.get("source", "")).lower())) if isinstance(ref, dict) else None
        return out or None

    def view_entity(self, prop, ent):
        """The entity as the site shows it: a copy, with a spell's class lists and the "Info"/"Images" content filled in."""
        ent = copy.deepcopy(ent)
        if prop == "spell" and "classes" not in ent:
            classes = self.spell_classes(ent)
            if classes:
                ent["classes"] = classes
        if "fluff" not in ent and (fluff := self.fluff(prop, ent)):
            ent["fluff"] = fluff
        return join_features(prop, ent, self.pool)


def make_own_version(ent, book_id):
    """A copy of an official entity, moved into a custom book."""
    out = copy.deepcopy(ent)
    drop_official_keys(out)
    out["source"] = book_id
    for f in out.get("_features") or []:  # a subclass's features move into the book with it
        f["source"] = book_id
        for key in IMPORT_DROP_KEYS:
            f.pop(key, None)
    if isinstance(out.get("inherits"), dict):
        out["inherits"]["source"] = book_id
        for key in IMPORT_DROP_KEYS:
            out["inherits"].pop(key, None)
    return out

# endregion


# region App

class EntityEditor(ttk.Frame):
    """Right-hand side: form tabs + JSON tab for one entry."""

    def __init__(self, master, pane, prop, index, ent, official=False):
        super().__init__(master)
        self.pane, self.app, self.prop, self.index, self.official = pane, pane.app, prop, index, official
        self.saved = copy.deepcopy(ent)
        # A creature based on another one: the forms show the whole stat block, only the differences are stored
        self.lookup = CreatureLookup(getattr(pane, "books", None)) if prop in COPY_PROPS else None
        self.stored = ent  # the entry as stored (with "_copy"), while the forms show it resolved
        self.copy_error = None

        header = ttk.Frame(self, padding=(16, 12, 16, 6))
        header.pack(fill="x")
        ttk.Label(header, text=f"{type_label(prop).upper()}   ·   {pane.book_name().upper()}", style="Kicker.TLabel").pack(anchor="w")
        row = ttk.Frame(header)
        row.pack(fill="x")
        self.l_title = ttk.Label(row, text=display_name(prop, ent), style="Title.TLabel")
        self.l_title.pack(side="left")
        if official:
            self.btn_save = ttk.Button(row, text="Save as my version...", style="Accent.TButton", command=pane.save_copy)
            if prop in NO_COPY_PROPS:
                self.btn_save.state(["disabled"])
        else:
            self.btn_save = ttk.Button(row, text="Save entry", style="Accent.TButton", command=pane.save_entry)
        self.btn_save.pack(side="right")
        ttk.Button(row, text="Revert", command=self.revert).pack(side="right", padx=6)

        row2 = ttk.Frame(header)
        row2.pack(fill="x", pady=(6, 0))
        self.v_shown = tk.BooleanVar(value=True)
        self.cb_shown = ttk.Checkbutton(row2, text="Shown on the site", variable=self.v_shown, command=self._toggle_shown)
        self.cb_shown.pack(side="left")
        self.l_shown = ttk.Label(row2, text="", style="Hint.TLabel")
        self.l_shown.pack(side="left", padx=10)
        # "+1" / "+2" / "+3" versions, created when the entry is saved
        self.v_versions, self.cb_versions = {}, {}
        if prop == "item" and not official:
            ttk.Label(row2, text="Also create:").pack(side="left", padx=(24, 4))
            for n in BONUS_LEVELS:
                self.v_versions[n] = tk.BooleanVar()
                self.cb_versions[n] = ttk.Checkbutton(row2, text=f"+{n}", variable=self.v_versions[n])
                self.cb_versions[n].pack(side="left", padx=(0, 6))
            self.l_versions = ttk.Label(row2, text="", style="Hint.TLabel")
            self.l_versions.pack(side="left")

        if official:
            note = (("Official classes can be hidden here, but not copied into your books: their subclasses, spell lists and tables all point to the "
                     "original. To change one, create your own class, or save your own version of one of its subclasses.")
                    if prop in NO_COPY_PROPS else
                    "Official books can't be changed directly. Edit this entry, then click \"Save as my version...\": "
                    "your version goes into one of your books, and this one is hidden.")
            ttk.Label(header, text=note, style="Hint.TLabel", wraplength=760, justify="left").pack(anchor="w", pady=(4, 0))

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        info = TYPES.get(prop)
        self.form = info.form(self.nb) if info else None
        if self.lookup is not None and isinstance(getattr(self.form, "features", None), FeaturesEditor):
            self.form.features.lookup = self.lookup
        if self.form:
            for title, frame in self.form.tabs:
                self.nb.add(frame, text=f"  {title}  ")

        frame_json = ttk.Frame(self.nb, padding=8)
        self.json_text = tk.Text(frame_json, wrap="none", undo=True, font=self.app.font_mono, relief="solid", borderwidth=1,
                                 highlightthickness=0, padx=6, pady=4)
        vsb = ttk.Scrollbar(frame_json, orient="vertical", command=self.json_text.yview)
        hsb = ttk.Scrollbar(frame_json, orient="horizontal", command=self.json_text.xview)
        self.json_text.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        hsb.pack(side="bottom", fill="x")
        vsb.pack(side="right", fill="y")
        self.json_text.pack(side="left", fill="both", expand=True)
        self.nb.add(frame_json, text="  JSON  ")
        if not self.form:
            ttk.Label(header, text="There is no form for this type; edit it as JSON.", style="Hint.TLabel").pack(anchor="w")
        self.l_based = ttk.Label(header, text="", style="Hint.TLabel", wraplength=760, justify="left")
        self.l_based.pack(anchor="w")

        self._switching = False
        self._last_tab = 0
        self._load(ent)
        self.nb.bind("<<NotebookTabChanged>>", self._on_tab_changed)
        self.refresh_shown()
        self.refresh_versions()

    def _is_json_tab(self, idx=None):
        idx = self.nb.index("current") if idx is None else idx
        return idx == self.nb.index("end") - 1

    def _set_json(self, ent):
        self.json_text.delete("1.0", "end")
        self.json_text.insert("1.0", json.dumps(ent, indent="\t", ensure_ascii=False))
        self.json_text.edit_reset()

    def _parse_json(self):
        text = self.json_text.get("1.0", "end")
        try:
            data = json.loads(text)
        except json.JSONDecodeError as ex:
            raise FormError(f"The JSON isn't valid: {ex.msg} (line {ex.lineno}, column {ex.colno}).") from ex
        if not isinstance(data, dict):
            raise FormError("The JSON must be a single object: { \"name\": ..., ... }")
        return data

    def _is_copy(self, ent):
        return self.lookup is not None and copy_base(ent) is not None

    def _full(self, ent):
        """What the forms show for a stored entry: copies resolved against their base. Sets copy_error if that fails."""
        self.copy_error = None
        if not self._is_copy(ent):
            return ent
        try:
            return self.lookup.resolve(ent)
        except fcp.CopyError as ex:
            self.copy_error = str(ex)
            return None

    def _from_form(self):
        """The entry to store, from the forms."""
        full = self.form.dump()
        if not self._is_copy(self.stored) or self.copy_error:
            return full
        try:
            return self.lookup.make_copy(full, self.stored)
        except fcp.CopyError as ex:
            raise FormError(str(ex)) from ex

    def _update_based_label(self):
        base = copy_base(self.stored) if self.lookup is not None else None
        if not base:
            text = ""
        elif self.copy_error:
            text = (f"Based on {base[0]} ({base[1]}). The form can't show this one ({self.copy_error}), so edit it in the JSON tab.")
        else:
            text = (f"Based on {base[0]} ({base[1]}). The form shows the whole stat block, but only your changes are saved, "
                    f"so later changes to {base[0]} show up here too. The JSON tab shows what is saved.")
        self.l_based.configure(text=text)
        if self.form:
            for i in range(len(self.form.tabs)):
                self.nb.tab(i, state="disabled" if self.copy_error else "normal")
            if self.copy_error:
                self._switching = True
                self.nb.select(self.nb.index("end") - 1)
                self._switching = False
                self._last_tab = self.nb.index("end") - 1

    def _load(self, ent):
        self.stored = ent
        full = self._full(ent)
        if self.form and full is not None:
            self.form.load(full)
        self._set_json(ent)
        self._update_based_label()

    def _on_tab_changed(self, _):
        if self._switching or not self.form:
            return
        new, old = self.nb.index("current"), self._last_tab
        try:
            if self._is_json_tab(new) and not self._is_json_tab(old):
                self.stored = self._from_form()
                self._set_json(self.stored)
            elif self._is_json_tab(old) and not self._is_json_tab(new):
                data = self._parse_json()
                full = self._full(data)
                if full is None:
                    raise FormError(f"The form can't show this entry: {self.copy_error}")
                self.stored = data
                self.form.load(full)
                self._update_based_label()
        except FormError as ex:
            messagebox.showerror("Can't switch tab", str(ex), parent=self)
            self._switching = True
            self.nb.select(old)
            self._switching = False
            return
        self._last_tab = new

    def value(self):
        if self.form is None or self._is_json_tab():
            return self._parse_json()
        return self._from_form()

    def wanted_versions(self):
        """The +n versions ticked for creation."""
        return [n for n, v in self.v_versions.items() if v.get() and self.cb_versions[n].instate(["!disabled"])]

    def refresh_versions(self):
        """Versions the book already has are ticked and locked; the item's own bonus and lower ones can't be created."""
        if not self.v_versions:
            return
        have, cur = bonus_versions(self.pane.book, self.saved), item_bonus(self.saved)
        for n, var in self.v_versions.items():
            var.set(n in have)
            self.cb_versions[n].state(["disabled"] if n in have or n <= cur or "_copy" in self.saved else ["!disabled"])
        self.l_versions.configure(text="versions when you save" + (" (locked: already in this book)" if have else ""))

    def is_dirty(self):
        if self.wanted_versions():
            return True
        try:
            return self.value() != self.saved
        except FormError:
            return True

    def mark_saved(self, ent):
        self.saved = copy.deepcopy(ent)
        self.l_title.configure(text=display_name(self.prop, ent))
        self._load(ent)
        self.refresh_shown()
        self.refresh_versions()

    def revert(self):
        self._load(self.saved)
        self.refresh_versions()
        self.app.set_status("Reverted unsaved changes.")

    def refresh_shown(self):
        if self.prop in NO_HIDE_PROPS:
            self.v_shown.set(True)
            self.cb_shown.state(["disabled"])
            self.l_shown.configure(text="Item properties can't be hidden on their own: they show wherever an item uses them.")
            return
        reason = self.app.site.hidden_reason(self.prop, self.saved, self.pane.book_id())
        self.v_shown.set(reason is None)
        self.cb_shown.state(["disabled"] if reason in ("book", "section") else ["!disabled"])
        self.l_shown.configure(text={
            "book": "Hidden, because the whole book is hidden.",
            "section": f"Hidden, because all {type_label(self.prop, plural=True).lower()} of this book are hidden.",
            "entry": "Hidden on the site.",
        }.get(reason, ""))

    def _toggle_shown(self):
        self.pane.set_entries_hidden([(self.prop, self.saved)], not self.v_shown.get())


class SelectionPanel(ttk.Frame):
    """Right-hand side for a whole section, or several entries: hide or show them on the site."""

    def __init__(self, master, pane, title, items, section=None):
        super().__init__(master, padding=(24, 18))
        self.pane, self.items, self.section = pane, items, section
        ttk.Label(self, text=pane.book_name().upper(), style="Kicker.TLabel").pack(anchor="w")
        ttk.Label(self, text=title, style="Title.TLabel").pack(anchor="w")
        self.l_count = ttk.Label(self, text="")
        self.l_count.pack(anchor="w", pady=(6, 14))
        bar = ttk.Frame(self)
        bar.pack(anchor="w")
        what = "all" if section else "these"
        self.btn_hide = ttk.Button(bar, text=f"Hide {what} on the site", command=lambda: self._set(True))
        self.btn_hide.pack(side="left")
        self.btn_show = ttk.Button(bar, text=f"Show {what} on the site", command=lambda: self._set(False))
        self.btn_show.pack(side="left", padx=6)
        self.l_note = ttk.Label(self, text="", style="Hint.TLabel", wraplength=600, justify="left")
        self.l_note.pack(anchor="w", pady=(10, 0))
        tip = ("To hide single entries, select them in the list (Ctrl+click or Shift+click to select several)."
               if section else "Tip: select a section's heading to hide or show all of it at once.")
        ttk.Label(self, text=f"{HIDE_HELP}\n\n{tip}", style="Hint.TLabel", wraplength=600, justify="left").pack(anchor="w", pady=(18, 0))
        self.refresh()

    def refresh(self):
        site, src = self.pane.app.site, self.pane.book_id()
        reasons = [site.hidden_reason(p, e, src) for p, e in self.items]
        n, n_hidden = len(reasons), sum(1 for r in reasons if r)
        self.l_count.configure(text=f"{n} entr{'y' if n == 1 else 'ies'}   ·   {n_hidden} hidden on the site" if n else "No entries.")
        book_hidden = site.is_source_hidden(src)
        if self.section:
            section_hidden = all(site.is_section_hidden(p, src) for p in self.pane.section_props(self.section))
            can_hide = not book_hidden and not section_hidden and n_hidden < n
            can_show = not book_hidden and n_hidden > 0
        else:
            can_hide = not book_hidden and any(r is None for r in reasons)
            can_show = not book_hidden and any(r == "entry" for r in reasons)
        self.btn_hide.state(["!disabled"] if can_hide else ["disabled"])
        self.btn_show.state(["!disabled"] if can_show else ["disabled"])
        note = ""
        if book_hidden:
            note = "The whole book is hidden. Tick \"Show this book on the site\" at the top to change this."
        elif not self.section and any(r == "section" for r in reasons):
            note = "Some of these are hidden because their whole section is hidden: select the section's heading in the list to show it."
        self.l_note.configure(text=note)

    def _set(self, hidden):
        if self.section:
            self.pane.set_section_hidden(self.section, hidden)
        else:
            self.pane.set_entries_hidden(self.items, hidden)


class BookPane(ttk.Frame):
    """One tab of the app: a book picker, a searchable list of the book's content, and the selected entry."""

    def __init__(self, master, app):
        super().__init__(master)
        self.app = app
        self.editor = None
        self.panel = None
        self._ignore_select = False

        header = ttk.Frame(self, padding=(14, 10))
        header.pack(fill="x")
        ttk.Label(header, text="Book").pack(side="left")
        self.c_book = ttk.Combobox(header, state="readonly", width=52)
        self.c_book.pack(side="left", padx=8)
        self.c_book.bind("<<ComboboxSelected>>", lambda _: self.on_book_selected())
        self._build_header(header)
        self.v_book_shown = tk.BooleanVar(value=True)
        self.cb_book_shown = ttk.Checkbutton(header, text="Show this book on the site", variable=self.v_book_shown, command=self.toggle_book)
        self.cb_book_shown.pack(side="left", padx=(16, 0))
        self.l_path = ttk.Label(header, text="", style="Hint.TLabel")
        self.l_path.pack(side="right")
        ttk.Separator(self).pack(fill="x")

        paned = ttk.PanedWindow(self, orient="horizontal")
        paned.pack(fill="both", expand=True)

        left = ttk.Frame(paned, padding=(12, 10, 6, 10))
        self.v_search = tk.StringVar()
        self.v_search.trace_add("write", lambda *_: self.refresh_tree())
        self.f_search = ttk.Entry(left, textvariable=self.v_search)
        self.f_search.pack(fill="x")
        ttk.Label(left, text="Type to filter by name", style="Hint.TLabel").pack(anchor="w")

        # Filters: type + shown/hidden, then type-specific ones (spell level, school, CR, ...)
        filters = ttk.Frame(left)
        filters.pack(fill="x", pady=(6, 0))
        self.c_type = Choice(filters, [(None, "All types")], width=20, on_change=self._on_type_filter)
        self.c_type.set_value(None)
        self.c_type.pack(side="left")
        self.c_status = Choice(filters, STATUS_FILTERS, on_change=self.refresh_tree)
        self.c_status.set_value(None)
        self.c_status.pack(side="left", padx=(6, 0))
        self.btn_clear = ttk.Button(filters, text="Clear", width=6, command=self.clear_filters)
        self.btn_clear.pack(side="right")
        self.facet_row = ttk.Frame(left)
        self.facet_row.pack(fill="x")
        self.facet_choices = []  # [(Facet, Choice)]
        self._facet_sig = None

        tree_frame = ttk.Frame(left)
        tree_frame.pack(fill="both", expand=True, pady=(6, 6))
        self.tree = ttk.Treeview(tree_frame, columns=("info",), show="tree", selectmode="extended")
        self.tree.column("#0", width=240, stretch=True)
        self.tree.column("info", width=130, stretch=False, anchor="e")
        self.tree.tag_configure("group", font=app.font_bold)
        self.tree.tag_configure("group_hidden", font=app.font_bold, foreground="#a0a0a0")
        self.tree.tag_configure("info", foreground="#777777")
        self.tree.tag_configure("hidden", foreground="#a8a8a8")
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.tree.bind("<<TreeviewSelect>>", lambda _: self.on_tree_select())
        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<space>", lambda _: (self.toggle_selected(), "break")[1])
        self.tree.bind("<Button-3>", self._on_right_click)
        self.menu = tk.Menu(self, tearoff=False)
        ttk.Label(left, text="Double-click an entry (or press Space) to hide or show it on the site. Right-click for more.",
                  style="Hint.TLabel", wraplength=380, justify="left").pack(anchor="w")

        self.buttons = ttk.Frame(left)
        self.buttons.pack(fill="x")
        self._build_buttons(self.buttons)
        paned.add(left, weight=1)

        self.right = ttk.Frame(paned)
        paned.add(self.right, weight=3)
        self.empty = ttk.Label(self.right, text="", style="Empty.TLabel", justify="center", anchor="center")

    # --- implemented by the two tabs ---

    def _build_header(self, header):
        pass

    def _build_buttons(self, bar):
        pass

    def book_id(self):
        raise NotImplementedError

    def book_name(self):
        raise NotImplementedError

    def groups(self):
        """{prop: [entity]} of the open book."""
        raise NotImplementedError

    def pool(self, prop):
        raise NotImplementedError

    def open_entry(self, prop, idx):
        raise NotImplementedError

    def _unsaved_question(self):
        raise NotImplementedError

    def _save_current(self):
        raise NotImplementedError

    # --- list ---

    def _book_label(self, sid, name):
        return f"{name}  ({sid})" + ("   - hidden" if self.app.site.is_source_hidden(sid) else "")

    def sections(self):
        """{heading's prop: [(prop, index, entity)]}: the open book's content as listed, types in LISTED_UNDER merged."""
        out = {}
        for prop, ents in self.groups().items():
            out.setdefault(LISTED_UNDER.get(prop, prop), []).extend((prop, i, e) for i, e in enumerate(ents) if isinstance(e, dict))
        return out

    def section_props(self, section):
        """The types listed under a heading in this book."""
        return list(dict.fromkeys(p for p, _, _ in self.sections().get(section, []))) or [section]

    # --- filters ---

    def clear_filters(self):
        self.v_search.set("")
        self.c_type.set_value(None)
        self.c_status.set_value(None)
        self._facet_sig = None
        self.refresh_tree()

    def _on_type_filter(self):
        self._facet_sig = None
        self.refresh_tree()

    def _sync_filters(self):
        """Keep the type list and the type-specific dropdowns in step with the open book."""
        groups = self.sections()
        props = sorted((p for p, rows in groups.items() if rows), key=prop_order)
        self.c_type.set_options([(None, "All types")] + [(p, f"{type_label(p, plural=True)} ({len(groups[p])})") for p in props])
        prop = self.c_type.get_value()
        sig = (self.book_id(), prop)
        if sig == self._facet_sig:
            return
        self._facet_sig = sig
        for child in self.facet_row.winfo_children():
            child.destroy()
        self.facet_choices = []
        ents = [e for _, _, e in groups.get(prop, [])] if prop else []
        for facet in FACETS.get(prop, []):
            counts = {}
            for e in ents:
                for v in facet.values(self, e):
                    counts[v] = counts.get(v, 0) + 1
            if len(counts) < 2:
                continue
            values = sorted(counts, key=lambda v: (facet.sort(v), str(v)))
            choice = Choice(self.facet_row, [(None, f"Any {facet.label if facet.label.isupper() else facet.label.lower()}")] +
                            [(v, f"{facet.label_of(v)} ({counts[v]})") for v in values], on_change=self.refresh_tree)
            choice.set_value(None)
            choice.pack(side="left", padx=(0, 6), pady=(6, 0))
            self.facet_choices.append((facet, choice))

    def _active_facets(self):
        out = []
        for facet, choice in self.facet_choices:
            v = choice.get_value()
            if v is not None and v is not CUSTOM:
                out.append((facet, v))
        return out

    def is_filtered(self):
        """True if the list doesn't show every entry of each listed section."""
        return bool(self.v_search.get().strip() or self.c_status.get_value() or self._active_facets())

    def filter_description(self):
        parts = [facet.label_of(v) for facet, v in self._active_facets()]
        status = self.c_status.get_value()
        if status:
            parts.append(f"{status} only")
        if self.v_search.get().strip():
            parts.append(f"\"{self.v_search.get().strip()}\"")
        return ", ".join(str(p) for p in parts)

    # --- list ---

    def _book_label(self, sid, name):
        return f"{name}  ({sid})" + ("   - hidden" if self.app.site.is_source_hidden(sid) else "")

    def refresh_tree(self):
        self._ignore_select = True
        keep = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())
        if self.book_id():
            self._sync_filters()
            query = self.v_search.get().strip().lower()
            only_prop, status, facets = self.c_type.get_value(), self.c_status.get_value(), self._active_facets()
            site, src = self.app.site, self.book_id()
            for section, rows in sorted(self.sections().items(), key=lambda sr: prop_order(sr[0])):
                if not rows or only_prop and section != only_prop:
                    continue
                reasons = {(p, i): site.hidden_reason(p, e, src) for p, i, e in rows}
                shown = [(p, i, e) for p, i, e in rows
                         if (not query or query in display_name(p, e).lower())
                         and (not status or (reasons[p, i] is None) == (status == "shown"))
                         and all(v in facet.values(self, e) for facet, v in facets)]
                if not shown:
                    continue
                n_hidden = sum(1 for r in reasons.values() if r)
                count = f"{len(shown)} of {len(rows)}" if len(shown) != len(rows) else f"{len(rows)}"
                count += "   all hidden" if n_hidden == len(rows) else f"   {n_hidden} hidden" if n_hidden else ""
                group = self.tree.insert("", "end", iid=f"g|{section}", text=type_label(section, plural=True), values=(count,), open=True,
                                         tags=("group_hidden" if n_hidden == len(rows) else "group",))
                for p, i, e in sorted(shown, key=lambda r: display_name(r[0], r[2]).lower()):
                    hidden = reasons[p, i] is not None
                    info = "Mundane" if p == "baseitem" else TYPES[p].info(e) if p in TYPES and TYPES[p].info else ""
                    self.tree.insert(group, "end", iid=f"e|{p}|{i}", text=display_name(p, e),
                                     values=("hidden" if hidden else info,), tags=("hidden" if hidden else "info",))
            if self.editor:
                keep = {f"e|{self.editor.prop}|{self.editor.index}"}
            keep = [iid for iid in keep if self.tree.exists(iid)]
            if keep:
                self.tree.selection_set(keep)
                self.tree.see(keep[0])
        self.update_idletasks()
        self._ignore_select = False

    def _restore_selection(self):
        self._ignore_select = True
        if self.editor:
            self.tree.selection_set(f"e|{self.editor.prop}|{self.editor.index}")
        self.update_idletasks()
        self._ignore_select = False

    def _entry(self, iid):
        _, prop, idx = iid.split("|")
        return prop, self.groups()[prop][int(idx)]

    def selection_items(self, sel=None):
        """(items, section) for the selected rows. A heading stands for what is listed under it; it is a whole
        section (hidden with one rule) only when nothing is filtered."""
        sel = self.tree.selection() if sel is None else sel
        if len(sel) == 1 and sel[0].startswith("g|") and not self.is_filtered():
            prop = sel[0].split("|")[1]
            return [(p, e) for p, _, e in self.sections().get(prop, [])], prop
        items = []
        for iid in sel:
            if iid.startswith("e|"):
                items.append(self._entry(iid))
            else:
                items += [self._entry(child) for child in self.tree.get_children(iid)]
        return list({id(e): (p, e) for p, e in items}.values()), None

    def on_tree_select(self):
        if self._ignore_select:
            return
        sel = self.tree.selection()
        if not sel:
            return
        if len(sel) == 1 and sel[0].startswith("e|"):
            _, prop, idx = sel[0].split("|")
            idx = int(idx)
            if self.editor and (self.editor.prop, self.editor.index) == (prop, idx):
                return
            if not self.confirm_leave():
                self._restore_selection()
                return
            self.open_entry(prop, idx)
            return
        if not self.confirm_leave():
            self._restore_selection()
            return
        self.close_editor()
        items, section = self.selection_items(sel)
        if section:
            title = type_label(section, plural=True)
        elif len(sel) == 1:  # a heading, with filters on
            prop = sel[0].split("|")[1]
            title = f"{type_label(prop, plural=True)}: {self.filter_description()}"
        else:
            title = f"{len(items)} entries selected"
        self.show_panel(title, items, section=section)

    # --- quick hide / show ---

    def _set_items_hidden(self, items, section, hidden):
        if section:
            self.set_section_hidden(section, hidden)
        elif items:
            self.set_entries_hidden(items, hidden)

    def toggle_entry(self, prop, ent):
        reason = self.app.site.hidden_reason(prop, ent, self.book_id())
        if reason == "book":
            self.app.set_status(f"\"{display_name(prop, ent)}\" is hidden because the whole book is hidden.")
        elif reason == "section":
            self.app.set_status(f"\"{display_name(prop, ent)}\" is hidden because all {type_label(prop, plural=True).lower()} "
                                "of this book are hidden. Select the heading to show them.")
        else:
            self.set_entries_hidden([(prop, ent)], reason is None)

    def toggle_selected(self):
        """Space: hide the selection, or show it if it is all hidden already."""
        items, section = self.selection_items()
        if not items:
            return
        site, src = self.app.site, self.book_id()
        all_hidden = all(site.hidden_reason(p, e, src) for p, e in items)
        if len(items) == 1 and not section:
            self.toggle_entry(*items[0])
        else:
            self._set_items_hidden(items, section, not all_hidden)

    def _on_double_click(self, e):
        iid = self.tree.identify_row(e.y)
        if not iid.startswith("e|") or self.tree.identify_region(e.x, e.y) not in ("tree", "cell"):
            return None  # headings: expand / collapse as usual
        self.toggle_entry(*self._entry(iid))
        return "break"

    def _on_right_click(self, e):
        iid = self.tree.identify_row(e.y)
        if not iid:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
            self.update()
        items, section = self.selection_items()
        if not items:
            return
        what = (f"all {type_label(section, plural=True).lower()}" if section else
                f"\"{display_name(*items[0])}\"" if len(items) == 1 else f"these {len(items)} entries")
        self.menu.delete(0, "end")
        self.menu.add_command(label=f"Hide {what} on the site", command=lambda: self._set_items_hidden(items, section, True))
        self.menu.add_command(label=f"Show {what} on the site", command=lambda: self._set_items_hidden(items, section, False))
        self._extend_menu(self.menu, items, section)
        self.menu.tk_popup(e.x_root, e.y_root)

    def _extend_menu(self, menu, items, section):
        pass

    # --- right-hand side ---

    def show_empty(self, text):
        self.empty.configure(text=text)
        self.empty.pack(fill="both", expand=True)

    def show_panel(self, title, items, section=None):
        self.close_editor()
        self.empty.pack_forget()
        self.panel = SelectionPanel(self.right, self, title, items, section)
        self.panel.pack(fill="both", expand=True)

    def close_editor(self):
        for w in (self.editor, self.panel):
            if w:
                w.destroy()
        self.editor = self.panel = None

    def _show_editor(self, editor):
        self.close_editor()
        self.empty.pack_forget()
        self.editor = editor
        editor.pack(fill="both", expand=True)
        self._ignore_select = True
        iid = f"e|{editor.prop}|{editor.index}"
        if self.tree.exists(iid):
            self.tree.selection_set(iid)
            self.tree.see(iid)
        self.update_idletasks()
        self._ignore_select = False

    def confirm_leave(self):
        """True if it's OK to leave the current entry (saving it if the user wants)."""
        if not self.editor or not self.editor.is_dirty():
            return True
        answer = messagebox.askyesnocancel("Unsaved changes", self._unsaved_question(), parent=self)
        if answer is None:
            return False
        if answer:
            return self._save_current()
        return True

    # --- hide / show on the site ---

    def refresh_site_state(self):
        sid = self.book_id()
        self.v_book_shown.set(not (sid and self.app.site.is_source_hidden(sid)))
        self.cb_book_shown.state(["!disabled"] if sid else ["disabled"])
        self._refresh_book_list_labels()
        self.refresh_tree()
        if self.editor:
            self.editor.refresh_shown()
        if self.panel:
            self.panel.refresh()

    def _refresh_book_list_labels(self):
        pass

    def toggle_book(self):
        sid = self.book_id()
        if not sid:
            return
        show = self.v_book_shown.get()
        if not show and sid.upper() in CORE_SOURCES and not messagebox.askyesno(
                "Hide a core book?", f"Hiding {self.book_name()} removes most of the site's core content (classes, races, "
                                     "common items, ...). Hide it anyway?", icon="warning", parent=self):
            self.v_book_shown.set(True)
            return
        self.app.site.update(add_sources=() if show else [sid], remove_sources=[sid] if show else ())
        self.app.on_site_changed(f"{self.book_name()} is now {'shown' if show else 'hidden'} on the site.")

    def _rows_for(self, items):
        src, rows = self.book_id(), []
        for prop, ent in items:
            if prop in NO_HIDE_PROPS:
                continue
            rows.append(exclude_row(prop, ent, src))
            rows += related_rows(prop, ent, self.pool, src)
        return rows

    def set_entries_hidden(self, items, hidden):
        rows = self._rows_for(items)
        if not rows:
            self.app.set_status("Item properties can't be hidden on their own.")
            return
        self.app.site.update(add_rows=rows if hidden else (), remove_rows=() if hidden else rows)
        what = f"\"{display_name(*items[0])}\"" if len(items) == 1 else f"{len(items)} entries"
        self.app.on_site_changed(f"{what} {'hidden' if hidden else 'shown'} on the site.")

    def set_section_hidden(self, prop, hidden):
        if prop in NO_HIDE_PROPS:
            self.app.set_status("Item properties can't be hidden on their own.")
            return
        src = self.book_id()
        add, remove = [], []
        for p in self.section_props(prop):
            entry_rows = self._rows_for([(p, e) for e in self.groups().get(p, []) if isinstance(e, dict)])
            sect = section_rows(p, src)
            if not hidden:
                remove += (sect or []) + entry_rows
            elif sect is None:
                add += entry_rows
            else:  # the section row covers them all
                add += sect
                remove += entry_rows
        self.app.site.update(add_rows=add, remove_rows=remove)
        self.app.on_site_changed(f"All {type_label(prop, plural=True).lower()} of {self.book_name()} {'hidden' if hidden else 'shown'} on the site.")


class CustomPane(BookPane):
    """"My books": the custom books in homebrew/."""

    def __init__(self, master, app):
        self.book = None
        self.books = []
        super().__init__(master, app)
        self.tree.bind("<Delete>", lambda _: self.delete_entry())

    def _build_header(self, header):
        ttk.Button(header, text="Reload", command=self.reload).pack(side="left")

    def _build_buttons(self, bar):
        self.btn_new = ttk.Menubutton(bar, text="+ New")
        menu = tk.Menu(self.btn_new, tearoff=False)
        for prop in TYPES:
            menu.add_command(label=TYPES[prop].label, command=lambda p=prop: self.new_entry(p))
            if prop == "monster":
                menu.add_command(label="Creature based on another...", command=self.new_based_on)
            if prop == MAIN_TYPES[-1]:
                menu.add_separator()
        self.btn_new["menu"] = menu
        self.btn_new.pack(side="left")
        self.btn_import = ttk.Button(bar, text="Import...", command=self.import_json)
        self.btn_import.pack(side="left", padx=4)
        self.btn_dup = ttk.Button(bar, text="Duplicate", command=self.duplicate_entry)
        self.btn_dup.pack(side="left")
        self.btn_del = ttk.Button(bar, text="Delete", command=self.delete_entry)
        self.btn_del.pack(side="left", padx=4)

    def book_id(self):
        return self.book.id if self.book else None

    def book_name(self):
        return self.book.name if self.book else ""

    def groups(self):
        # class/subclass features are edited inside their class or subclass, not listed on their own
        return {p: self.book.data[p] for p in self.book.props() if p not in FEATURE_PROPS} if self.book else {}

    def pool(self, prop):
        return self.book.data.get(prop, []) if self.book else []

    def spell_classes(self, ent):
        return ent.get("classes")

    def _unsaved_question(self):
        return f"Save changes to \"{self.editor.saved.get('name', '')}\"?"

    def _save_current(self):
        return self.save_entry()

    def _refresh_book_list_labels(self):
        cur = self.c_book.current()
        self.c_book.configure(values=[self._book_label(b.id, b.name) for b in self.books])
        if cur >= 0:
            self.c_book.current(cur)

    # --- books ---

    def reload(self):
        if not self.confirm_leave():
            return
        self.books, errors = list_books()
        self._refresh_book_list_labels()
        if errors:
            messagebox.showwarning("Some books couldn't be read", "\n".join(errors), parent=self)
        keep = self.book.id if self.book else None
        idx = next((i for i, b in enumerate(self.books) if b.id == keep), 0)
        if self.books:
            self.c_book.current(idx)
            self.open_book(self.books[idx])
        else:
            self.book = None
            self.c_book.set("")
            self.l_path.configure(text="")
            self.close_editor()
            self.refresh_site_state()
            self.show_empty("No custom books yet.\n\nCreate one in the Source Manager (tools/faleria-manager.bat),\nthen click Reload.")
        for btn in (self.btn_new, self.btn_import, self.btn_dup, self.btn_del):
            btn.state(["!disabled"] if self.books else ["disabled"])

    def on_book_selected(self):
        idx = self.c_book.current()
        if self.book and idx >= 0 and self.books[idx].id == self.book.id:
            return
        if not self.confirm_leave():
            self.c_book.current(next(i for i, b in enumerate(self.books) if b.id == self.book.id))
            return
        self.open_book(self.books[idx])

    def open_book(self, book):
        self.book = book
        self.c_book.current(self.books.index(book))
        self.l_path.configure(text=f"homebrew/{book.path.name}")
        self.close_editor()
        self.refresh_site_state()
        total = sum(len(book.data[p]) for p in book.props())
        self.show_empty("Select an entry on the left, or create one with \"+ New\"." if total else
                        "This book is empty.\n\nAdd content with \"+ New\" or \"Import...\",\nor save your own version of an official entry.")
        self.app.set_status(f"Opened {book.name}: {total} entr{'y' if total == 1 else 'ies'}.")

    def find_book(self, book_id):
        return next((b for b in self.books if b.id == book_id), None)

    # --- entries ---

    def open_entry(self, prop, idx):
        ent = join_features(prop, self.book.data[prop][idx], self.pool, self.book.id)
        self._show_editor(EntityEditor(self.right, self, prop, idx, ent))

    def save_entry(self):
        ed = self.editor
        if not ed:
            return False
        try:
            ent = ed.value()
        except FormError as ex:
            messagebox.showerror("Can't save", str(ex), parent=self)
            return False
        name = str(ent.get("name", "")).strip()
        if not name:
            messagebox.showerror("Can't save", "The entry needs a name.", parent=self)
            return False
        ent.setdefault("source", self.book.id)
        if ent["source"] != self.book.id and not messagebox.askyesno(
                "Different source", f"This entry's source is \"{ent['source']}\", not this book's ID (\"{self.book.id}\"). "
                                    "It won't be listed under this book on the site. Save anyway?", parent=self):
            return False
        if self.book.find(ed.prop, name, exclude_index=ed.index, parent=ent.get("raceName")) is not None:
            messagebox.showerror("Name already used", f"This book already has a {type_label(ed.prop).lower()} named \"{name}\". "
                                                      "Names must be unique per type.", parent=self)
            return False
        versions = self._plan_versions(ed, ent) if ed.prop == "item" else []
        if versions is None:
            return False
        # A hidden entry stays hidden when renamed
        old_row, new_row = exclude_row(ed.prop, ed.saved, self.book.id), exclude_row(ed.prop, ent, self.book.id)
        if row_key(old_row) != row_key(new_row) and self.app.site.is_row_hidden(old_row):
            self.app.site.update(add_rows=[new_row], remove_rows=[old_row])
        put_entity(self.book, ed.prop, ed.index, ent, old=ed.saved)
        for idx, version in versions:
            put_entity(self.book, "item", idx, version)
        self.book.save()
        moved = (self._rename_subraces(ed.saved, ent) if ed.prop == "race" else
                 self._rename_subclasses(ed.saved, ent) if ed.prop == "class" else
                 self._rename_copies(ed.prop, ed.saved, ent) if ed.prop in COPY_PROPS else 0)
        ed.mark_saved(ent)
        self.refresh_tree()
        what = {"race": "subrace(s)", "class": "subclass(es)"}.get(ed.prop, "creature(s) based on it")
        self.app.set_status(f"Saved \"{name}\" to homebrew/{self.book.path.name}." + (f" {moved} {what} now point to the new name." if moved else "")
                            + (f" Also saved {', '.join(v['name'] for _, v in versions)}." if versions else ""))
        return True

    def _plan_versions(self, ed, ent):
        """
        The +1 / +2 / +3 versions to store with an item: [(index or None for a new one, entity)], or None to cancel the save.
        Ticked ones are created. Existing ones are rewritten from the item only if it changed in a way that affects them
        and the user agrees.
        """
        wanted, have = ed.wanted_versions(), bonus_versions(self.book, ed.saved)
        too_low = [n for n in wanted if n <= item_bonus(ent)]
        if too_low:
            messagebox.showerror("Can't save", f"This item is already +{item_bonus(ent)}, so it can't have a "
                                               f"+{too_low[0]} version. Untick it first.", parent=self)
            return None
        out = []
        for n in wanted:
            version = make_bonus_version(ent, n)
            if self.book.find("item", version["name"], exclude_index=ed.index) is not None:
                messagebox.showerror("Name already used", f"This book already has an item named \"{version['name']}\".", parent=self)
                return None
            out.append((None, version))

        if not is_bonus_root(self.book, ed.saved):
            return out
        updates = []
        for n, idx in have.items():
            if n <= item_bonus(ent) or n <= item_bonus(ed.saved):
                continue
            version = make_bonus_version(ent, n)
            if version == make_bonus_version(ed.saved, n) or version == self.book.data["item"][idx]:
                continue
            if self.book.find("item", version["name"], exclude_index=idx) is None:
                updates.append((idx, version))
        if updates:
            names = ", ".join(f"\"{self.book.data['item'][i]['name']}\"" for i, _ in updates)
            answer = messagebox.askyesnocancel(
                "Update its versions too?", f"You changed \"{ed.saved.get('name', '')}\". Update {names} to match?\n\n"
                "Yes: they are rewritten from this item. Changes you made to them by hand are lost.\n"
                "No: only this item is saved.", parent=self)
            if answer is None:
                return None
            if answer:
                for idx, version in updates:  # a hidden version stays hidden when renamed
                    old_row = exclude_row("item", self.book.data["item"][idx], self.book.id)
                    new_row = exclude_row("item", version, self.book.id)
                    if row_key(old_row) != row_key(new_row) and self.app.site.is_row_hidden(old_row):
                        self.app.site.update(add_rows=[new_row], remove_rows=[old_row])
                out += updates
        return out

    def _rename_subraces(self, old, new):
        """After a race is renamed, point its subraces (in every book) at the new name. Returns how many changed."""
        old_key = (old.get("name"), old.get("source", self.book.id))
        new_key = (new.get("name"), new.get("source", self.book.id))
        if old_key == new_key:
            return 0
        moved, add_rows, remove_rows = 0, [], []
        for book in [self.book] + [b for b in self.books if b.path != self.book.path]:
            changed = False
            for sub in book.data.get("subrace", []):
                if isinstance(sub, dict) and (sub.get("raceName"), sub.get("raceSource")) == old_key:
                    old_row = exclude_row("subrace", sub, book.id)
                    sub["raceName"], sub["raceSource"] = new_key
                    if self.app.site.is_row_hidden(old_row):  # a hidden subrace stays hidden
                        remove_rows.append(old_row)
                        add_rows.append(exclude_row("subrace", sub, book.id))
                    moved, changed = moved + 1, True
            if changed:
                book.save()
        if add_rows or remove_rows:
            self.app.site.update(add_rows=add_rows, remove_rows=remove_rows)
        return moved

    def _rename_copies(self, prop, old, new):
        """After an entry is renamed, point the entries based on it (in every book) at the new name."""
        old_key = (old.get("name"), old.get("source", self.book.id))
        new_key = (new.get("name"), new.get("source", self.book.id))
        if old_key == new_key:
            return 0
        moved = 0
        for book, i in copies_of(self.books, prop, *old_key):
            book.data[prop][i]["_copy"]["name"], book.data[prop][i]["_copy"]["source"] = new_key
            book.save()
            moved += 1
        return moved

    def _rename_subclasses(self, old, new):
        """After a class is renamed, point its subclasses (in every book) and their features at the new name."""
        old_key = (old.get("name"), old.get("source", self.book.id))
        new_key = (new.get("name"), new.get("source", self.book.id))
        if old_key == new_key:
            return 0
        moved = 0
        for book in [self.book] + [b for b in self.books if b.path != self.book.path]:
            changed = False
            for i, sub in enumerate(book.data.get("subclass", [])):
                if isinstance(sub, dict) and (sub.get("className"), sub.get("classSource")) == old_key:
                    joined = join_features("subclass", sub, lambda p, b=book: b.data.get(p, []), book.id)
                    joined["className"], joined["classSource"] = new_key  # features and references follow on save
                    put_entity(book, "subclass", i, joined, old=sub)
                    moved, changed = moved + 1, True
            if changed:
                book.save()
        return moved

    def _selected(self):
        sel = self.tree.selection()
        if len(sel) != 1 or not sel[0].startswith("e|"):
            return None
        _, prop, idx = sel[0].split("|")
        return prop, int(idx)

    def new_entry(self, prop):
        if not self.book or not self.confirm_leave():
            return
        ent = TYPES[prop].template(self.book.id)
        ent["name"] = self.book.unique_name(prop, ent["name"], parent=ent.get("raceName"))
        if prop == "subclass":
            ent["shortName"] = ent["name"]
        idx = put_entity(self.book, prop, None, ent)
        self.book.save()
        self.close_editor()
        self.refresh_tree()
        self.open_entry(prop, idx)
        self.editor.form.f_name.focus_set()
        self.editor.form.f_name.select_range(0, "end")
        self.app.set_status(f"Created \"{ent['name']}\". Fill it in and click Save entry.")

    def new_based_on(self, base=None):
        """A new creature that copies another one ("_copy"): its stats come from the base, only changes are stored."""
        if not self.book or not self.confirm_leave():
            return
        lookup = CreatureLookup(self.books)
        base = base or ask_base_creature(self.app, lookup)
        if not base:
            return
        ent = {"name": self.book.unique_name("monster", base[0]), "source": self.book.id, "_copy": {"name": base[0], "source": base[1]}}
        raw = lookup(*base)
        if raw and raw.get("hasToken") and not any(raw.get(k) for k in ("token", "tokenHref", "tokenUrl")):
            ent["token"] = {"name": raw["name"], "source": raw["source"]}  # official art: show the base's token
        try:
            lookup.resolve(ent)
        except fcp.CopyError as ex:
            messagebox.showerror("Can't use this creature", f"\"{base[0]}\" can't be used as a base here: {ex}", parent=self)
            return
        idx = put_entity(self.book, "monster", None, ent)
        self.book.save()
        self.close_editor()
        self.refresh_tree()
        self.open_entry("monster", idx)
        self.editor.form.f_name.focus_set()
        self.editor.form.f_name.select_range(0, "end")
        self.app.set_status(f"Created \"{ent['name']}\", based on {base[0]} ({base[1]}). Rename it, change what is different, and click Save entry.")

    def duplicate_entry(self):
        target = self._selected()
        if not target or not self.confirm_leave():
            return
        prop, idx = target
        ent = join_features(prop, self.book.data[prop][idx], self.pool, self.book.id)
        ent["name"] = self.book.unique_name(prop, f"{ent.get('name', '')} (copy)", parent=ent.get("raceName"))
        if prop == "subclass":  # the short name tells subclasses (and their features) apart
            ent["shortName"] = f"{ent.get('shortName') or ent['name']} (copy)"
        self.book.data[prop].insert(idx + 1, {})
        put_entity(self.book, prop, idx + 1, ent)
        self.book.save()
        self.close_editor()
        self.refresh_tree()
        self.open_entry(prop, idx + 1)
        self.app.set_status(f"Duplicated as \"{ent['name']}\".")

    def delete_entry(self):
        target = self._selected()
        if not target:
            return
        prop, idx = target
        ent = self.book.data[prop][idx]
        name = ent.get("name", "")
        based = copies_of(self.books, prop, name, ent.get("source", self.book.id)) if prop in COPY_PROPS else []
        warn = (f"\n\n{len(based)} entr{'y is' if len(based) == 1 else 'ies are'} based on it "
                f"({', '.join(b.data[prop][i].get('name', '') for b, i in based[:5])}{', ...' if len(based) > 5 else ''}). "
                "They will stop working on the site." if based else "")
        if not messagebox.askyesno("Delete entry?", f"Delete the {type_label(prop).lower()} \"{name}\" from {self.book.name}?{warn}",
                                   icon="warning", parent=self):
            return
        self.close_editor()
        row = exclude_row(prop, ent, self.book.id)
        if self.app.site.is_row_hidden(row):
            self.app.site.update(remove_rows=[row])
        remove_entity(self.book, prop, idx)
        self.book.save()
        self.refresh_tree()
        self.show_empty("Deleted. Select another entry, or create one with \"+ New\".")
        self.app.set_status(f"Deleted \"{name}\".")

    def import_json(self):
        if not self.book or not self.confirm_leave():
            return
        dialog = ImportDialog(self.app, self.book)
        self.wait_window(dialog)
        if not dialog.result:
            return
        pairs, replace = dialog.result
        added, replaced, skipped = 0, 0, []
        last = None
        for prop, ent in pairs:
            items = self.book.items(prop)
            existing = self.book.find(prop, str(ent.get("name", "")), parent=ent.get("raceName"))
            if existing is not None and ent.get("source") == self.book.id:
                if replace:
                    items[existing] = ent
                    replaced += 1
                    last = (prop, existing)
                else:
                    skipped.append(ent.get("name"))
                continue
            items.append(ent)
            added += 1
            last = (prop, len(items) - 1)
        self.book.save()
        self.close_editor()
        self.refresh_tree()
        if last:
            self.open_entry(*last)
        msg = f"Imported {added} new, replaced {replaced}" + (f", skipped {len(skipped)} (same name)" if skipped else "") + "."
        self.app.set_status(msg)
        unknown = sorted({p for p, _ in pairs if p not in TYPES})
        if unknown:
            messagebox.showinfo("Imported", f"{msg}\n\nThese types have no form and are edited as JSON: {', '.join(unknown)}.", parent=self)

    def add_own_version(self, book, prop, ent):
        """Put an entry into a book (replacing one with the same name), save, and open it. Returns False if cancelled."""
        existing = book.find(prop, str(ent.get("name", "")), parent=ent.get("raceName"))
        if existing is not None:
            if not messagebox.askyesno("Replace?", f"{book.name} already has a {type_label(prop).lower()} named \"{ent['name']}\". "
                                                   "Replace it with this version?", parent=self):
                return False
            old = join_features(prop, book.data[prop][existing], lambda p: book.data.get(p, []), book.id)
            idx = put_entity(book, prop, existing, ent, old=old)
        else:
            idx = put_entity(book, prop, None, ent)
        book.save()
        if self.book is not book:
            if not self.confirm_leave():
                return True
            self.open_book(book)
        else:
            self.close_editor()
        self.refresh_tree()
        self.open_entry(prop, idx)
        return True


class OfficialPane(BookPane):
    """"Official books": everything in data/. Read-only: hide parts of it, or save your own version of an entry."""

    def __init__(self, master, app):
        self.index = None
        self.source = None
        super().__init__(master, app)
        self.show_empty("Loading official content...")

    def _build_buttons(self, bar):
        ttk.Label(bar, text="Official content is never changed.\nSelect entries to hide them, or to save your own version.",
                  style="Hint.TLabel", justify="left").pack(side="left")

    def ensure_loaded(self):
        if self.index is not None:
            return
        self.app.set_status("Loading official content...")
        self.app.config(cursor="watch")
        self.app.update_idletasks()
        try:
            self.index = OfficialIndex()
        finally:
            self.app.config(cursor="")
        self._refresh_book_list_labels()
        ids = [sid for sid, _ in self.index.books]
        self.open_source(ids[ids.index("PHB")] if "PHB" in ids else ids[0] if ids else None)

    def book_id(self):
        return self.source

    def book_name(self):
        return dict(self.index.books).get(self.source, self.source or "") if self.index else ""

    def groups(self):
        return self.index.content.get(self.source, {}) if self.index and self.source else {}

    def pool(self, prop):
        return self.index.pool(prop) if self.index else []

    def spell_classes(self, ent):
        return ent.get("classes") or self.index.spell_classes(ent)

    def _unsaved_question(self):
        return f"Save your changes to \"{self.editor.saved.get('name', '')}\" as your own version?"

    def _save_current(self):
        return self.save_copy()

    def _refresh_book_list_labels(self):
        if not self.index:
            return
        cur = self.c_book.current()
        self.c_book.configure(values=[self._book_label(sid, name) for sid, name in self.index.books])
        if cur >= 0:
            self.c_book.current(cur)

    def on_book_selected(self):
        idx = self.c_book.current()
        sid = self.index.books[idx][0]
        if sid == self.source:
            return
        if not self.confirm_leave():
            self.c_book.current([s for s, _ in self.index.books].index(self.source))
            return
        self.open_source(sid)

    def open_source(self, sid):
        self.source = sid
        self.close_editor()
        if sid:
            self.c_book.current([s for s, _ in self.index.books].index(sid))
            total = sum(len(v) for v in self.groups().values())
            self.l_path.configure(text=f"official: {sid}")
            self.show_empty("Select an entry to see it, hide it, or save your own version of it.\n"
                            "Select a heading (e.g. \"Spells\") to hide or show all of it.")
            self.app.set_status(f"Opened {self.book_name()}: {total} entries.")
        self.refresh_site_state()

    def open_entry(self, prop, idx):
        ent = self.index.view_entity(prop, self.groups()[prop][idx])
        self._show_editor(EntityEditor(self.right, self, prop, idx, ent, official=True))

    def save_copy(self):
        ed = self.editor
        if not ed or ed.prop in NO_COPY_PROPS:
            return False
        try:
            ent = ed.value()
        except FormError as ex:
            messagebox.showerror("Can't save", str(ex), parent=self)
            return False
        custom = self.app.custom
        if not custom.books:
            messagebox.showinfo("No books yet", "Your version is saved into one of your own books, and you don't have any yet.\n\n"
                                                "Create one in the Source Manager (tools/faleria-manager.bat), then click Reload in \"My books\".",
                                parent=self)
            return False
        result = ask_copy_target(self.app, custom.books, custom.book, display_name(ed.prop, ed.saved), self.book_name())
        if not result:
            return False
        book, hide = result
        original = self.groups()[ed.prop][ed.index]
        mine = make_own_version(ent, book.id)
        if not custom.add_own_version(book, ed.prop, mine):
            return False
        if hide:
            self.app.site.update(add_rows=self._rows_for([(ed.prop, original)]))
        ed.mark_saved(ed.saved)  # drop the unsaved edits here: they now live in your book
        self.app.nb.select(custom)
        self.app.on_site_changed(f"Saved your version of \"{mine['name']}\" to {book.name}"
                                 + (f"; the original in {self.book_name()} is hidden." if hide else "."))
        return True


def ask_copy_target(app, books, default, name, source_name):
    """Ask which book gets your version, and whether to hide the original. Returns (book, hide) or None."""
    dialog = CopyDialog(app, books, default, name, source_name)
    app.wait_window(dialog)
    return dialog.result


class CopyDialog(tk.Toplevel):
    def __init__(self, app, books, default, name, source_name):
        super().__init__(app)
        self.books = books
        self.result = None
        self.title("Save as my version")
        self.transient(app)
        self.resizable(False, False)
        body = ttk.Frame(self, padding=18)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Save as my version", style="Title.TLabel").pack(anchor="w")
        ttk.Label(body, text=f"Your version of \"{name}\" will be saved in:").pack(anchor="w", pady=(8, 4))
        self.c_book = ttk.Combobox(body, state="readonly", width=48, values=[f"{b.name}  ({b.id})" for b in books])
        self.c_book.current(books.index(default) if default in books else 0)
        self.c_book.pack(anchor="w")
        self.v_hide = tk.BooleanVar(value=True)
        ttk.Checkbutton(body, text=f"Hide the original from {source_name} on the site", variable=self.v_hide).pack(anchor="w", pady=(12, 0))
        ttk.Label(body, text="Recommended, so the site doesn't list both versions.", style="Hint.TLabel").pack(anchor="w", padx=(22, 0))
        buttons = ttk.Frame(body)
        buttons.pack(fill="x", pady=(16, 0))
        ttk.Button(buttons, text="Save", style="Accent.TButton", command=self.ok).pack(side="right")
        ttk.Button(buttons, text="Cancel", command=self.destroy).pack(side="right", padx=6)
        self.bind("<Return>", lambda _: self.ok())
        self.bind("<Escape>", lambda _: self.destroy())
        self.grab_set()

    def ok(self):
        self.result = (self.books[self.c_book.current()], self.v_hide.get())
        self.destroy()


def ask_base_creature(app, lookup):
    """Ask which creature a new one is based on. Returns (name, source) or None."""
    dialog = BaseCreatureDialog(app, lookup)
    app.wait_window(dialog)
    return dialog.result


class BaseCreatureDialog(tk.Toplevel):
    def __init__(self, app, lookup):
        super().__init__(app)
        self.result = None
        self.choices = lookup.choices()
        self.shown = []
        self.title("New creature based on another")
        self.transient(app)
        body = ttk.Frame(self, padding=18)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="New creature based on another", style="Title.TLabel").pack(anchor="w")
        ttk.Label(body, text="Pick the creature to start from: one of yours or an official one. The new creature gets all of its stats, "
                             "and you only change what is different. Later changes to the original show up in the new one too.",
                  style="Hint.TLabel", wraplength=520, justify="left").pack(anchor="w", pady=(4, 10))
        self.v_search = tk.StringVar()
        self.v_search.trace_add("write", lambda *_: self._refresh())
        entry = ttk.Entry(body, textvariable=self.v_search, width=60)
        entry.pack(fill="x")
        ttk.Label(body, text="Type to filter by name", style="Hint.TLabel").pack(anchor="w")
        frame = ttk.Frame(body)
        frame.pack(fill="both", expand=True, pady=(6, 0))
        self.lb = tk.Listbox(frame, height=16, width=70, activestyle="none", exportselection=False)
        vsb = ttk.Scrollbar(frame, orient="vertical", command=self.lb.yview)
        self.lb.configure(yscrollcommand=vsb.set)
        self.lb.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.lb.bind("<Double-1>", lambda _: self.ok())
        buttons = ttk.Frame(body)
        buttons.pack(fill="x", pady=(12, 0))
        ttk.Button(buttons, text="Create", style="Accent.TButton", command=self.ok).pack(side="right")
        ttk.Button(buttons, text="Cancel", command=self.destroy).pack(side="right", padx=6)
        self.bind("<Return>", lambda _: self.ok())
        self.bind("<Escape>", lambda _: self.destroy())
        self._refresh()
        entry.focus_set()
        self.grab_set()

    def _refresh(self):
        words = self.v_search.get().lower().split()
        self.shown = [c for c in self.choices if all(w in c[0].lower() for w in words)][:500]
        self.lb.delete(0, "end")
        for name, src, yours in self.shown:
            self.lb.insert("end", f"{name}   ({src}{', yours' if yours else ''})")
        if self.shown:
            self.lb.selection_set(0)

    def ok(self):
        sel = self.lb.curselection()
        if not sel:
            return
        name, src, _ = self.shown[sel[0]]
        self.result = (name, src)
        self.destroy()


def ask_abilities(app, lookup, section):
    """Pick traits / actions from any creature. Returns a list of copies of the chosen blocks, or None."""
    app.configure(cursor="watch")
    app.update_idletasks()
    try:
        abilities = lookup.abilities()
    finally:
        app.configure(cursor="")
    dialog = AbilityDialog(app, abilities, section)
    app.wait_window(dialog)
    return dialog.result


def ability_label(a):
    section = dict(MONSTER_SECTIONS).get(a["section"], a["section"])
    who = f"{a['creature']} ({a['source']}{', yours' if a['yours'] else ''})"
    more = f" and {a['others']} more" if a["others"] else ""
    return f"{a['block']['name']}   ·   {section}   ·   {who}{more}"


def ability_preview(block):
    text = entries_to_text(block.get("entries"))
    if text is None or set(block) - {"name", "entries"}:
        text = json.dumps(block, indent=2, ensure_ascii=False)
    return f"{block['name']}\n\n{text}"


class AbilityDialog(tk.Toplevel):
    ALL = "All sections"

    def __init__(self, app, abilities, section):
        super().__init__(app)
        self.result = None
        self.abilities = abilities
        self.shown = []
        self.title("Insert traits or actions")
        self.geometry("900x560")
        self.transient(app)
        body = ttk.Frame(self, padding=18)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Insert from another creature", style="Title.TLabel").pack(anchor="w")
        label = dict(MONSTER_SECTIONS).get(section, section)
        ttk.Label(body, text=f"Pick traits or actions from any creature, yours or official. They are copied into {label}, "
                             "where you can change them. Ctrl+click or Shift+click to pick several.",
                  style="Hint.TLabel", wraplength=840, justify="left").pack(anchor="w", pady=(4, 10))
        bar = ttk.Frame(body)
        bar.pack(fill="x")
        self.v_search = tk.StringVar()
        self.v_search.trace_add("write", lambda *_: self._refresh())
        entry = ttk.Entry(bar, textvariable=self.v_search, width=50)
        entry.pack(side="left", fill="x", expand=True)
        self.v_section = tk.StringVar(value=label)
        combo = ttk.Combobox(bar, textvariable=self.v_section, state="readonly", width=18,
                             values=[self.ALL] + [lbl for _, lbl in MONSTER_SECTIONS])
        combo.pack(side="left", padx=(8, 0))
        combo.bind("<<ComboboxSelected>>", lambda _: self._refresh())
        ttk.Label(body, text="Type to filter by name or by creature, e.g. \"bite\" or \"pack tactics wolf\"",
                  style="Hint.TLabel").pack(anchor="w")

        pane = ttk.Frame(body)
        pane.pack(fill="both", expand=True, pady=(6, 0))
        self.lb = tk.Listbox(pane, width=70, activestyle="none", exportselection=False, selectmode="extended")
        vsb = ttk.Scrollbar(pane, orient="vertical", command=self.lb.yview)
        self.lb.configure(yscrollcommand=vsb.set)
        self.lb.pack(side="left", fill="both", expand=True)
        vsb.pack(side="left", fill="y")
        self.lb.bind("<<ListboxSelect>>", lambda _: self._preview())
        self.lb.bind("<Double-1>", lambda _: self.ok())
        self.preview = tk.Text(pane, width=40, wrap="word", relief="solid", borderwidth=1, padx=6, pady=4,
                               font="TkTextFont", highlightthickness=0, state="disabled")
        self.preview.pack(side="left", fill="both", expand=True, padx=(10, 0))

        buttons = ttk.Frame(body)
        buttons.pack(fill="x", pady=(12, 0))
        self.l_count = ttk.Label(buttons, text="", style="Hint.TLabel")
        self.l_count.pack(side="left")
        ttk.Button(buttons, text="Insert", style="Accent.TButton", command=self.ok).pack(side="right")
        ttk.Button(buttons, text="Cancel", command=self.destroy).pack(side="right", padx=6)
        self.bind("<Return>", lambda _: self.ok())
        self.bind("<Escape>", lambda _: self.destroy())
        self._refresh()
        entry.focus_set()
        self.grab_set()

    def _refresh(self):
        words = self.v_search.get().lower().split()
        label = self.v_section.get()
        section = next((p for p, lbl in MONSTER_SECTIONS if lbl == label), None)
        matches = [a for a in self.abilities
                   if (section is None or a["section"] == section)
                   and all(w in f"{a['block']['name']} {a['creature']}".lower() for w in words)]
        self.shown = matches[:500]
        self.lb.delete(0, "end")
        for a in self.shown:
            self.lb.insert("end", ability_label(a))
        more = f", showing the first {len(self.shown)}" if len(matches) > len(self.shown) else ""
        self.l_count.configure(text=f"{len(matches)} found{more}")
        if self.shown:
            self.lb.selection_set(0)
        self._preview()

    def _preview(self):
        sel = self.lb.curselection()
        self.preview.configure(state="normal")
        self.preview.delete("1.0", "end")
        if sel:
            self.preview.insert("1.0", ability_preview(self.shown[sel[-1]]["block"]))
        self.preview.configure(state="disabled")

    def ok(self):
        sel = self.lb.curselection()
        if not sel:
            return
        self.result = [copy.deepcopy(self.shown[i]["block"]) for i in sel]
        self.destroy()


class ImportDialog(tk.Toplevel):
    def __init__(self, app, book):
        super().__init__(app)
        self.app, self.book = app, book
        self.result = None
        self.title("Import JSON")
        self.geometry("760x560")
        self.transient(app)

        body = ttk.Frame(self, padding=16)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Import JSON", style="Title.TLabel").pack(anchor="w")
        ttk.Label(body, text="Paste one entry, a list of entries, or a whole homebrew file (e.g. exported from the site's homebrew builder).",
                  style="Hint.TLabel").pack(anchor="w", pady=(0, 8))

        bar = ttk.Frame(body)
        bar.pack(fill="x", pady=(0, 6))
        ttk.Button(bar, text="Load .json file...", command=self.load_file).pack(side="left")
        pack_label(bar, "Type", padx=(16, 6))
        self.c_type = Choice(bar, [(None, "Auto-detect")] + [(p, TYPES[p].label) for p in TYPES])
        self.c_type.set_value(None)
        self.c_type.pack(side="left")

        self.text = tk.Text(body, wrap="none", font=app.font_mono, relief="solid", borderwidth=1, highlightthickness=0, padx=6, pady=4)
        self.text.pack(fill="both", expand=True)

        opts = ttk.Frame(body)
        opts.pack(fill="x", pady=(8, 0))
        self.v_source = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts, text=f"Move into this book (set source to {book.id}; drops page numbers, art and reprint links)",
                        variable=self.v_source).pack(anchor="w")
        self.v_replace = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts, text="Replace entries that have the same name (otherwise they are skipped)", variable=self.v_replace).pack(anchor="w")

        buttons = ttk.Frame(body)
        buttons.pack(fill="x", pady=(12, 0))
        ttk.Button(buttons, text="Import", style="Accent.TButton", command=self.ok).pack(side="right")
        ttk.Button(buttons, text="Cancel", command=self.destroy).pack(side="right", padx=6)

        self.grab_set()
        self.text.focus_set()

    def load_file(self):
        path = filedialog.askopenfilename(parent=self, title="Choose a JSON file", filetypes=[("JSON", "*.json"), ("All files", "*.*")])
        if path:
            with open(path, encoding="utf-8") as f:
                self.text.delete("1.0", "end")
                self.text.insert("1.0", f.read())

    def ok(self):
        prop = self.c_type.get_value()
        try:
            self.result = (parse_import(self.text.get("1.0", "end"), None if prop is CUSTOM else prop, self.book.id, self.v_source.get()),
                           self.v_replace.get())
        except FormError as ex:
            messagebox.showerror("Can't import", str(ex), parent=self)
            return
        self.destroy()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("FaleriaTools - Content Editor")
        self.geometry("1320x820")
        self.minsize(1040, 620)
        self._setup_style()
        self.site = SiteConfig()

        self.nb = ttk.Notebook(self, style="Main.TNotebook")
        self.nb.pack(fill="both", expand=True, padx=6, pady=(6, 0))
        self.custom = CustomPane(self.nb, self)
        self.official = OfficialPane(self.nb, self)
        self.nb.add(self.custom, text="   My books   ")
        self.nb.add(self.official, text="   Official books   ")
        self.nb.bind("<<NotebookTabChanged>>", lambda _: self._on_tab())

        ttk.Separator(self).pack(fill="x", pady=(6, 0))
        self.l_status = ttk.Label(self, text="", style="Hint.TLabel", padding=(14, 4))
        self.l_status.pack(fill="x")

        self.bind_all("<MouseWheel>", self._on_wheel)
        self.bind_class("TCombobox", "<MouseWheel>", lambda e: (self._on_wheel(e), "break")[1])
        self.bind("<Control-s>", lambda _: self.pane()._save_current())
        self.bind("<Control-d>", lambda _: self.custom.duplicate_entry() if self.pane() is self.custom else None)
        self.bind("<Control-f>", lambda _: self.pane().f_search.focus_set())
        self.protocol("WM_DELETE_WINDOW", self.on_close)

        self.custom.reload()

    def pane(self):
        return self.official if self.nb.select() == str(self.official) else self.custom

    def _on_tab(self):
        if self.pane() is self.official:
            self.official.ensure_loaded()

    def on_site_changed(self, message=None):
        for pane in (self.custom, self.official):
            pane.refresh_site_state()
        if message:
            self.set_status(f"{message}   Saved to faleria-config.json.")

    # --- look and feel ---

    def _setup_style(self):
        style = ttk.Style(self)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        elif "clam" in style.theme_names():
            style.theme_use("clam")
        base = tkfont.nametofont("TkDefaultFont")
        base.configure(size=10)
        tkfont.nametofont("TkTextFont").configure(size=10)
        family = base.actual("family")
        self.font_bold = (family, 10, "bold")
        self.font_mono = ("Consolas", 10) if "Consolas" in tkfont.families() else ("Courier New", 10)
        style.configure("Title.TLabel", font=(family, 16, "bold"))
        style.configure("Kicker.TLabel", font=(family, 8, "bold"), foreground="#2f6fd0")
        style.configure("Section.TLabel", font=(family, 10, "bold"))
        style.configure("Hint.TLabel", foreground="#808080")
        style.configure("Empty.TLabel", foreground="#909090", font=(family, 11))
        style.configure("Accent.TButton", font=(family, 10, "bold"))
        style.configure("Treeview", rowheight=26)
        style.configure("TNotebook.Tab", padding=(10, 4))
        style.configure("Main.TNotebook.Tab", padding=(14, 6), font=(family, 10, "bold"))

    def _on_wheel(self, e):
        w = self.winfo_containing(e.x_root, e.y_root)
        while w is not None:
            if isinstance(w, (tk.Text, tk.Listbox, ttk.Treeview)):
                return
            if isinstance(w, ScrollFrame):
                w.scroll(e.delta)
                return
            w = w.master

    def set_status(self, text):
        self.l_status.configure(text=text)

    def on_close(self):
        if self.custom.confirm_leave() and self.official.confirm_leave():
            self.destroy()

# endregion


if __name__ == "__main__":
    App().mainloop()
