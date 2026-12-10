"""
FaleriaTools source manager.

A small desktop app (Python 3 standard library only: tkinter) that edits:
  - faleria-config.json      which sources are disabled site-wide, and which are tagged "Faleria"
  - homebrew/index.json      which custom book files the site loads
  - homebrew/<ID>.json       one file per custom book (a 5etools homebrew file)

Run it:  double-click tools/faleria-manager.bat, or:  python tools/faleria_manager.py
Changes only reach the live site once they are committed and pushed.
"""

import json
import re
import time
import tkinter as tk
from pathlib import Path
from tkinter import colorchooser, messagebox, ttk

REPO = Path(__file__).resolve().parent.parent
CONFIG_PATH = REPO / "faleria-config.json"
BREW_DIR = REPO / "homebrew"
BREW_INDEX_PATH = BREW_DIR / "index.json"

# Disabling these hides most of the site's core content (classes, races, base items, ...)
CORE_SOURCES = {"PHB", "MM", "DMG"}

CSS_PATH = REPO / "css" / "main.css"
HEX_COLOR = re.compile(r"^#?([0-9a-fA-F]{6}|[0-9a-fA-F]{3})$")

ID_PATTERN = re.compile(r"^[A-Za-z][A-Za-z0-9_-]{1,19}$")

GROUP_LABELS = {
    "core": "Core",
    "supplement": "Supplement",
    "supplement-alt": "Supplement",
    "setting": "Setting",
    "setting-alt": "Setting",
    "homecraft": "Supplement",
    "recipe": "Supplement",
    "screen": "Screen",
    "organized-play": "Organized Play",
    "other": "Other",
}


# region JSON helpers

def read_json(path, default=None):
    if not path.exists():
        return default
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def write_json(path, data):
    """Write JSON the way the repo formats it: tab indentation, LF endings, trailing newline."""
    text = json.dumps(data, indent="\t", ensure_ascii=False) + "\n"
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)

# endregion


# region Data model

class Source:
    def __init__(self, json_id, name, kind, published="", custom_file=None):
        self.id = json_id
        self.name = name
        self.kind = kind  # "Core", "Adventure", "Custom", ...
        self.published = published or ""
        self.custom_file = custom_file  # Path, for custom books only

    @property
    def is_custom(self):
        return self.custom_file is not None


def _js_string(expr, consts):
    """Value of a simple JS string expression: "text", `text ${Parser.X}`, or Parser.X. None otherwise."""
    expr = expr.strip()
    if m := re.fullmatch(r'"([^"\\]*)"', expr):
        return m.group(1)
    if m := re.fullmatch(r"Parser\.(\w+)", expr):
        return consts.get(m.group(1))
    if m := re.fullmatch(r"`([^`\\]*)`", expr):
        parts = re.split(r"\$\{Parser\.(\w+)\}", m.group(1))
        values = [consts.get(name) for name in parts[1::2]]
        if None in values:
            return None
        return "".join(p if i % 2 == 0 else values[i // 2] for i, p in enumerate(parts))
    return None


def _parser_constants(parser):
    """Every `Parser.NAME = <string expression>;` in parser.js, with templates and references resolved."""
    raw = dict(re.findall(r"^Parser\.(\w+) = (.+);$", parser, re.MULTILINE))
    consts = {}
    for _ in range(5):  # a few passes resolve constants built from other constants
        for name, expr in raw.items():
            if name not in consts and (value := _js_string(expr, consts)) is not None:
                consts[name] = value
    return consts


def load_official_sources():
    """Every official source the site knows about (read-only), sorted by name."""
    out = {}

    # 1. Parser source definitions: every source the site knows about
    parser = (REPO / "js" / "parser.js").read_text(encoding="utf-8")
    consts = _parser_constants(parser)
    for const, expr in re.findall(r'^Parser\.SOURCE_JSON_TO_FULL\[Parser\.(\w+)\] = (.+);$', parser, re.MULTILINE):
        sid, full = consts.get(const), _js_string(expr, consts)
        if sid and full:
            out[sid] = Source(sid, full, "Other")

    # 2. Books and adventures: nicer names, groups and dates
    for path, key, default_kind in ((REPO / "data" / "books.json", "book", None), (REPO / "data" / "adventures.json", "adventure", "Adventure")):
        for ent in (read_json(path, {}) or {}).get(key, []):
            sid = ent.get("source") or ent.get("id")
            kind = default_kind or GROUP_LABELS.get(ent.get("group"), "Other")
            out[sid] = Source(sid, ent.get("name", sid), kind, ent.get("published", ""))

    # 3. Collections whose parts are adventures (e.g. TftYP for TftYP-AtG, ...) are adventures too
    for src in out.values():
        if src.kind == "Other" and any(o.kind == "Adventure" and o.id.startswith(f"{src.id}-") for o in out.values()):
            src.kind = "Adventure"

    return sorted(out.values(), key=lambda s: (s.name.lower(), s.id))


def normalize_color(color):
    """'#a1b2c3' for a hex color given with or without '#', else None."""
    m = HEX_COLOR.match(str(color or "").strip())
    if not m:
        return None
    h = m.group(1).lower()
    return "#" + ("".join(c * 2 for c in h) if len(h) == 3 else h)


def load_default_colors(css_path=None):
    """{source ID: CSS color} for the official books: the site's `.ve-source__ID{color:...}` rules (day mode)."""
    try:
        css = (css_path or CSS_PATH).read_text(encoding="utf-8")
    except OSError:
        return {}
    out = {}
    for selectors, color in re.findall(r"((?:\.ve-source__[\w-]+,?)+)\{color:([^;}!]+)", css):
        for sid in re.findall(r"\.ve-source__([\w-]+)", selectors):
            out.setdefault(sid, color.strip())
    return out


class Repo:
    """Reads and writes everything the app edits."""

    def __init__(self):
        self.official = load_official_sources()
        self.official_ids_lower = {s.id.lower() for s in self.official}
        self.default_colors = load_default_colors()
        self.load()

    # --- mutable state ---

    def load(self):
        config = read_json(CONFIG_PATH, {}) or {}
        self.disabled = set(config.get("disabledSources", []))
        self.faleria = set(config.get("faleriaSources", []))
        self.color_overrides = {k: c for k, v in (config.get("sourceColors") or {}).items() if (c := normalize_color(v))}
        self.load_custom()

    def load_custom(self):
        """Re-read only the custom book files (keeps unsaved enable/disable changes)."""
        self.brew_index = read_json(BREW_INDEX_PATH, {"toImport": []}) or {"toImport": []}
        self.custom = []
        self.custom_colors = {}  # custom book ID -> color; saved into the book's own file (_meta.sources[].color)
        for filename in self.brew_index.get("toImport", []):
            path = BREW_DIR / filename
            brew = read_json(path)
            if not brew:
                continue
            for src in brew.get("_meta", {}).get("sources", []):
                self.custom.append(Source(src["json"], src.get("full", src["json"]), "Custom", src.get("dateReleased", ""), custom_file=path))
                if color := normalize_color(src.get("color")):
                    self.custom_colors[src["json"]] = color
        self._saved_custom_colors = dict(self.custom_colors)

    def all_sources(self):
        return sorted(self.custom, key=lambda s: s.name.lower()) + self.official

    def save_config(self):
        existing = read_json(CONFIG_PATH, {}) or {}
        existing["disabledSources"] = sorted(self.disabled, key=str.lower)
        existing["faleriaSources"] = sorted(self.faleria, key=str.lower)
        if self.color_overrides:
            existing["sourceColors"] = dict(sorted(self.color_overrides.items(), key=lambda kv: kv[0].lower()))
        else:
            existing.pop("sourceColors", None)
        write_json(CONFIG_PATH, existing)
        for sid in {*self.custom_colors, *self._saved_custom_colors}:
            if self.custom_colors.get(sid) != self._saved_custom_colors.get(sid) and any(s.id == sid for s in self.custom):
                self._write_book_color(sid, self.custom_colors.get(sid))
        self._saved_custom_colors = dict(self.custom_colors)

    # --- colors ---

    def is_custom_id(self, sid):
        return any(s.id == sid for s in self.custom)

    def default_color(self, sid):
        """The color the site gives a book when nobody picked one (None for custom books: plain text)."""
        return None if self.is_custom_id(sid) else self.default_colors.get(sid)

    def color(self, sid):
        """The color a book is shown in on the site."""
        if self.is_custom_id(sid):
            return self.custom_colors.get(sid)
        return self.color_overrides.get(sid) or self.default_colors.get(sid)

    def set_color(self, sid, color):
        """Pick a color (None = back to the default). Saved with the rest of the Sources tab."""
        color = normalize_color(color)
        if self.is_custom_id(sid):
            if color:
                self.custom_colors[sid] = color
            else:
                self.custom_colors.pop(sid, None)
        elif color and color != normalize_color(self.default_colors.get(sid)):
            self.color_overrides[sid] = color
        else:
            self.color_overrides.pop(sid, None)

    def _write_book_color(self, sid, color):
        path = self.get_custom(sid).custom_file
        brew = read_json(path)
        for source in brew["_meta"]["sources"]:
            if source["json"] == sid:
                if color:
                    source["color"] = color.lstrip("#")
                else:
                    source.pop("color", None)
        write_json(path, brew)

    # --- custom books ---

    def is_id_taken(self, sid):
        low = sid.lower()
        return low in self.official_ids_lower or any(s.id.lower() == low for s in self.custom)

    def create_book(self, sid, full, abbreviation, authors, version, url, is_faleria, color=None):
        path = BREW_DIR / f"{sid}.json"
        if path.exists():
            raise ValueError(f"The file homebrew/{path.name} already exists.")

        now = int(time.time())
        source = {"json": sid, "abbreviation": abbreviation or sid, "full": full, "version": version or "1.0.0"}
        if authors:
            source["authors"] = authors
        if url:
            source["url"] = url
        if normalize_color(color):
            source["color"] = normalize_color(color).lstrip("#")

        brew = {
            "_meta": {
                "sources": [source],
                "dateAdded": now,
                "dateLastModified": now,
                "edition": "classic",
            },
        }
        write_json(path, brew)

        self.brew_index.setdefault("toImport", []).append(path.name)
        write_json(BREW_INDEX_PATH, self.brew_index)

        if is_faleria:
            self.faleria.add(sid)
        self.save_config()
        self.load_custom()

    def update_book(self, sid, full, abbreviation, authors, version, url, color=None):
        src_ent = self.get_custom(sid)
        brew = read_json(src_ent.custom_file)
        for source in brew["_meta"]["sources"]:
            if source["json"] != sid:
                continue
            source["full"] = full
            source["abbreviation"] = abbreviation or sid
            source["version"] = version or "1.0.0"
            color_hex = (normalize_color(color) or "").lstrip("#")
            for key, val in (("authors", authors), ("url", url), ("color", color_hex)):
                if val:
                    source[key] = val
                else:
                    source.pop(key, None)
        brew["_meta"]["dateLastModified"] = int(time.time())
        write_json(src_ent.custom_file, brew)
        # keep the unsaved color picks of the other books (this one's color was just written to its file)
        pending = {s.id: self.custom_colors.get(s.id) for s in self.custom if s.id != sid}
        self.load_custom()
        for other, color in pending.items():
            if color:
                self.custom_colors[other] = color
            else:
                self.custom_colors.pop(other, None)

    def delete_book(self, sid):
        src_ent = self.get_custom(sid)
        path = src_ent.custom_file
        self.brew_index["toImport"] = [f for f in self.brew_index.get("toImport", []) if f != path.name]
        write_json(BREW_INDEX_PATH, self.brew_index)
        path.unlink(missing_ok=True)
        self.disabled.discard(sid)
        self.faleria.discard(sid)
        self.save_config()
        self.load_custom()

    def get_custom(self, sid):
        return next(s for s in self.custom if s.id == sid)

    def get_book_meta(self, sid):
        src_ent = self.get_custom(sid)
        brew = read_json(src_ent.custom_file) or {}
        meta = next((s for s in brew.get("_meta", {}).get("sources", []) if s["json"] == sid), {})
        content = {k: len(v) for k, v in brew.items() if k != "_meta" and isinstance(v, list) and v}
        return meta, content

# endregion


# region UI

def to_hex(widget, color):
    """Any Tk/CSS color name or hex -> '#rrggbb' (None if Tk doesn't know it)."""
    if not color:
        return None
    try:
        r, g, b = widget.winfo_rgb(color)
    except tk.TclError:
        return None
    return f"#{r // 256:02x}{g // 256:02x}{b // 256:02x}"


def ask_color(parent, initial, title):
    try:
        return colorchooser.askcolor(color=initial or "#4a6898", title=title, parent=parent)[1]
    except tk.TclError:
        return colorchooser.askcolor(title=title, parent=parent)[1]


class SourcesTab(ttk.Frame):
    """Enable/disable any source site-wide, and toggle the Faleria tag on custom books."""

    COLUMNS = ("enabled", "faleria", "color", "kind", "id", "name", "published")

    def __init__(self, master, app):
        super().__init__(master, padding=8)
        self.app = app
        self.repo = app.repo

        top = ttk.Frame(self)
        top.pack(fill="x")
        ttk.Label(top, text="Search:").pack(side="left")
        self.var_search = tk.StringVar()
        self.var_search.trace_add("write", lambda *_: self.refresh())
        ttk.Entry(top, textvariable=self.var_search, width=30).pack(side="left", padx=(4, 12))
        self.var_only_disabled = tk.BooleanVar()
        ttk.Checkbutton(top, text="Only disabled", variable=self.var_only_disabled, command=self.refresh).pack(side="left")
        self.var_only_custom = tk.BooleanVar()
        ttk.Checkbutton(top, text="Only custom", variable=self.var_only_custom, command=self.refresh).pack(side="left", padx=8)

        frame_tree = ttk.Frame(self)
        frame_tree.pack(fill="both", expand=True, pady=8)
        self.tree = ttk.Treeview(frame_tree, columns=self.COLUMNS, show="headings", selectmode="extended")
        for col, label, width, anchor in (
            ("enabled", "Enabled", 70, "center"),
            ("faleria", "Faleria", 60, "center"),
            ("color", "Color", 100, "w"),
            ("kind", "Type", 110, "w"),
            ("id", "ID", 110, "w"),
            ("name", "Name", 420, "w"),
            ("published", "Published", 100, "w"),
        ):
            self.tree.heading(col, text=label)
            self.tree.column(col, width=width, anchor=anchor, stretch=(col == "name"))
        self.tree.tag_configure("disabled", foreground="#999999")
        self.tree.tag_configure("custom", background="#eef4ff")
        scroll = ttk.Scrollbar(frame_tree, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", lambda _: self.toggle_enabled())

        bottom = ttk.Frame(self)
        bottom.pack(fill="x")
        ttk.Button(bottom, text="Enable / disable selected", command=self.toggle_enabled).pack(side="left")
        ttk.Button(bottom, text="Toggle Faleria tag", command=self.toggle_faleria).pack(side="left", padx=6)
        ttk.Button(bottom, text="Color...", command=self.pick_color).pack(side="left")
        ttk.Button(bottom, text="Default color", command=self.reset_color).pack(side="left", padx=(6, 18))
        ttk.Button(bottom, text="Enable all", command=self.enable_all).pack(side="left")
        ttk.Button(bottom, text="Disable all official", command=self.disable_all).pack(side="left", padx=6)
        self.btn_save = ttk.Button(bottom, text="Save", command=self.save)
        self.btn_save.pack(side="right")
        self.lbl_status = ttk.Label(bottom, text="")
        self.lbl_status.pack(side="right", padx=10)

        ttk.Label(
            self,
            text="Double-click a row to enable/disable it. Disabled sources are hidden for every visitor of the site. The Faleria tag applies to "
                 "custom books only.\nColor: how a book's name is shown on the site (lists, filters, search). * = changed from the site's default.",
            foreground="#666666",
        ).pack(fill="x", pady=(6, 0))

        self.refresh()

    def refresh(self):
        query = self.var_search.get().strip().lower()
        selected = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())
        for s in self.repo.all_sources():
            is_disabled = s.id in self.repo.disabled
            if query and query not in s.name.lower() and query not in s.id.lower():
                continue
            if self.var_only_disabled.get() and not is_disabled:
                continue
            if self.var_only_custom.get() and not s.is_custom:
                continue
            color = to_hex(self, self.repo.color(s.id))
            tags = (["disabled"] if is_disabled else [self._color_tag(color)] if color else []) + (["custom"] if s.is_custom else [])
            changed = color and s.id in self.repo.color_overrides
            self.tree.insert("", "end", iid=s.id, tags=tags, values=(
                "no" if is_disabled else "yes",
                "★" if s.id in self.repo.faleria else "",
                f"● {color}{' *' if changed else ''}" if color else "(none)",
                s.kind,
                s.id,
                s.name,
                s.published,
            ))
        self.tree.selection_set([iid for iid in selected if self.tree.exists(iid)])
        self._update_status()

    def _color_tag(self, color):
        """A row tag that shows the row's text in the book's color (disabled rows stay grey)."""
        tag = f"color{color}"
        self.tree.tag_configure(tag, foreground=color)
        return tag

    def pick_color(self):
        ids = list(self.tree.selection())
        if not ids:
            messagebox.showinfo("Pick a book", "Select one or more books first.")
            return
        initial = to_hex(self, self.repo.color(ids[0]))
        color = ask_color(self, initial, f"Color for {ids[0]}" if len(ids) == 1 else f"Color for {len(ids)} books")
        if not color:
            return
        for sid in ids:
            self.repo.set_color(sid, color)
        self.app.mark_dirty()
        self.refresh()

    def reset_color(self):
        ids = list(self.tree.selection())
        for sid in ids:
            self.repo.set_color(sid, None)
        if ids:
            self.app.mark_dirty()
            self.refresh()

    def _update_status(self):
        n_disabled = len(self.repo.disabled)
        dirty = " • unsaved changes" if self.app.is_dirty else ""
        self.lbl_status.configure(text=f"{n_disabled} disabled{dirty}")

    def toggle_enabled(self):
        ids = list(self.tree.selection())
        if not ids:
            return
        to_disable = [sid for sid in ids if sid not in self.repo.disabled]
        core_hit = sorted(set(to_disable) & CORE_SOURCES)
        if core_hit and not messagebox.askyesno(
            "Disable core book?",
            f"Disabling {', '.join(core_hit)} hides a large part of the site (classes, races, base items, ...). Continue?",
        ):
            return
        for sid in ids:
            if sid in self.repo.disabled:
                self.repo.disabled.discard(sid)
            else:
                self.repo.disabled.add(sid)
        self.app.mark_dirty()
        self.refresh()

    def toggle_faleria(self):
        ids = list(self.tree.selection())
        custom_ids = {s.id for s in self.repo.custom}
        non_custom = [sid for sid in ids if sid not in custom_ids]
        if non_custom:
            messagebox.showinfo("Custom books only", "The Faleria tag can only be set on custom books (create them in the \"Custom books\" tab).")
        for sid in ids:
            if sid not in custom_ids:
                continue
            if sid in self.repo.faleria:
                self.repo.faleria.discard(sid)
            else:
                self.repo.faleria.add(sid)
            self.app.mark_dirty()
        self.refresh()

    def enable_all(self):
        if self.repo.disabled:
            self.repo.disabled.clear()
            self.app.mark_dirty()
            self.refresh()

    def disable_all(self):
        """Disable every official source; custom books stay as they are (handy for testing your own content)."""
        if not messagebox.askyesno(
            "Disable all official sources?",
            "This hides every official book and adventure (including PHB, MM and DMG), leaving only your custom books.\n\n"
            "Nothing changes on the site until you click Save, commit and push. Use \"Enable all\" to undo.",
        ):
            return
        self.repo.disabled |= {s.id for s in self.repo.official}
        self.app.mark_dirty()
        self.refresh()

    def save(self):
        self.repo.save_config()
        self.app.mark_clean()
        self.refresh()


class BooksTab(ttk.Frame):
    """Create, edit and delete custom books (homebrew sources)."""

    def __init__(self, master, app):
        super().__init__(master, padding=8)
        self.app = app
        self.repo = app.repo
        self.editing_id = None

        # Left: list of custom books
        left = ttk.Frame(self)
        left.pack(side="left", fill="both", expand=True)
        ttk.Label(left, text="Custom books").pack(anchor="w")
        self.tree = ttk.Treeview(left, columns=("id", "name", "faleria"), show="headings", selectmode="browse", height=18)
        for col, label, width in (("id", "ID", 100), ("name", "Name", 280), ("faleria", "Faleria", 60)):
            self.tree.heading(col, text=label)
            self.tree.column(col, width=width, anchor="center" if col == "faleria" else "w", stretch=(col == "name"))
        self.tree.pack(fill="both", expand=True, pady=4)
        self.tree.bind("<<TreeviewSelect>>", lambda _: self.on_select())
        self.lbl_content = ttk.Label(left, text="", foreground="#666666", wraplength=420, justify="left")
        self.lbl_content.pack(anchor="w")

        # Right: form
        right = ttk.LabelFrame(self, text="Book details", padding=10)
        right.pack(side="left", fill="y", padx=(10, 0))

        self.vars = {key: tk.StringVar() for key in ("full", "id", "abbreviation", "authors", "version", "url")}
        self.var_faleria = tk.BooleanVar(value=True)
        rows = (
            ("full", "Full name *", "e.g. Faleria Beginner's Guide"),
            ("id", "ID *", "short and unique, e.g. FalBG (cannot change later)"),
            ("abbreviation", "Abbreviation", "shown on the site; defaults to the ID"),
            ("authors", "Authors", "comma-separated"),
            ("version", "Version", "defaults to 1.0.0"),
            ("url", "URL", "optional"),
        )
        self.entries = {}
        for i, (key, label, hint) in enumerate(rows):
            ttk.Label(right, text=label).grid(row=i * 2, column=0, sticky="w", pady=(6 if i else 0, 0))
            entry = ttk.Entry(right, textvariable=self.vars[key], width=40)
            entry.grid(row=i * 2, column=1, sticky="we", pady=(6 if i else 0, 0))
            ttk.Label(right, text=hint, foreground="#888888").grid(row=i * 2 + 1, column=1, sticky="w")
            self.entries[key] = entry
        self.chk_faleria = ttk.Checkbutton(right, text="Tag as Faleria", variable=self.var_faleria)
        self.chk_faleria.grid(row=len(rows) * 2, column=1, sticky="w", pady=8)

        self.var_color = tk.StringVar()
        ttk.Label(right, text="Color").grid(row=len(rows) * 2 + 1, column=0, sticky="w")
        line = ttk.Frame(right)
        line.grid(row=len(rows) * 2 + 1, column=1, sticky="w")
        self.swatch = tk.Label(line, width=4, relief="solid", borderwidth=1)
        self.swatch.pack(side="left")
        self._swatch_bg = self.swatch.cget("background")
        self.lbl_color = ttk.Label(line, text="", width=10)
        self.lbl_color.pack(side="left", padx=6)
        ttk.Button(line, text="Choose...", command=self.choose_color).pack(side="left")
        ttk.Button(line, text="None", command=lambda: self.set_form_color(None)).pack(side="left", padx=4)
        ttk.Label(right, text="how the book's name is shown on the site", foreground="#888888").grid(row=len(rows) * 2 + 2, column=1, sticky="w")

        buttons = ttk.Frame(right)
        buttons.grid(row=len(rows) * 2 + 3, column=0, columnspan=2, sticky="we", pady=(8, 0))
        ttk.Button(buttons, text="New", command=self.clear_form).pack(side="left")
        self.btn_save = ttk.Button(buttons, text="Create book", command=self.save)
        self.btn_save.pack(side="left", padx=6)
        self.btn_delete = ttk.Button(buttons, text="Delete book", command=self.delete)
        self.btn_delete.pack(side="right")

        self.refresh()
        self.clear_form()

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for s in sorted(self.repo.custom, key=lambda s: s.name.lower()):
            color = self.repo.color(s.id)
            tags = ()
            if color:
                self.tree.tag_configure(f"color{color}", foreground=color)
                tags = (f"color{color}",)
            self.tree.insert("", "end", iid=s.id, tags=tags, values=(s.id, s.name, "★" if s.id in self.repo.faleria else ""))

    def set_form_color(self, color):
        color = normalize_color(color)
        self.var_color.set(color or "")
        self.swatch.configure(background=color or self._swatch_bg)
        self.lbl_color.configure(text=color or "(none)")

    def choose_color(self):
        color = ask_color(self, self.var_color.get() or None, "Book color")
        if color:
            self.set_form_color(color)

    def clear_form(self):
        self.editing_id = None
        self.set_form_color(None)
        self.tree.selection_remove(self.tree.selection())
        for key, var in self.vars.items():
            var.set("1.0.0" if key == "version" else "")
        self.var_faleria.set(True)
        self.entries["id"].state(["!disabled"])
        self.chk_faleria.state(["!disabled"])
        self.btn_save.configure(text="Create book")
        self.btn_delete.state(["disabled"])
        self.lbl_content.configure(text="")

    def on_select(self):
        sel = self.tree.selection()
        if not sel:
            return
        sid = sel[0]
        meta, content = self.repo.get_book_meta(sid)
        self.editing_id = sid
        self.vars["full"].set(meta.get("full", ""))
        self.vars["id"].set(sid)
        self.vars["abbreviation"].set(meta.get("abbreviation", ""))
        self.vars["authors"].set(", ".join(meta.get("authors", [])))
        self.vars["version"].set(meta.get("version", ""))
        self.vars["url"].set(meta.get("url", ""))
        self.var_faleria.set(sid in self.repo.faleria)
        self.set_form_color(self.repo.color(sid))
        self.entries["id"].state(["disabled"])
        self.chk_faleria.state(["disabled"])  # toggled from the Sources tab, so it's saved with the other config
        self.btn_save.configure(text="Save changes")
        self.btn_delete.state(["!disabled"])
        path = self.repo.get_custom(sid).custom_file
        summary = ", ".join(f"{n} {k}" for k, n in sorted(content.items())) or "no content yet"
        self.lbl_content.configure(text=f"File: homebrew/{path.name}\nContent: {summary}")

    def _read_form(self):
        full = self.vars["full"].get().strip()
        sid = self.vars["id"].get().strip()
        authors = [a.strip() for a in self.vars["authors"].get().split(",") if a.strip()]
        return full, sid, self.vars["abbreviation"].get().strip(), authors, self.vars["version"].get().strip(), self.vars["url"].get().strip()

    def save(self):
        full, sid, abbreviation, authors, version, url = self._read_form()
        if not full:
            messagebox.showerror("Missing name", "Please enter the book's full name.")
            return

        if self.editing_id:
            self.repo.update_book(self.editing_id, full, abbreviation, authors, version, url, self.var_color.get() or None)
            self.app.on_books_changed(select=self.editing_id)
            return

        if not ID_PATTERN.match(sid):
            messagebox.showerror("Invalid ID", "The ID must start with a letter and use 2-20 letters, digits, '-' or '_' (no spaces).")
            return
        if self.repo.is_id_taken(sid):
            messagebox.showerror("ID already used", f"The ID \"{sid}\" is already used by another source. Pick a different one.")
            return
        if self.app.is_dirty and not messagebox.askyesno("Unsaved changes", "Creating a book also saves your unsaved changes in the Sources tab. Continue?"):
            return
        try:
            self.repo.create_book(sid, full, abbreviation, authors, version, url, self.var_faleria.get(), self.var_color.get() or None)
        except ValueError as e:
            messagebox.showerror("Could not create book", str(e))
            return
        self.app.mark_clean()
        self.app.on_books_changed(select=sid)
        messagebox.showinfo("Book created", f"Created homebrew/{sid}.json.\n\nAdd spells, items, creatures and more to it with the Content Editor (tools/faleria-content.bat).")

    def delete(self):
        if not self.editing_id:
            return
        sid = self.editing_id
        meta, content = self.repo.get_book_meta(sid)
        warning = f"\n\nIt contains content ({', '.join(f'{n} {k}' for k, n in content.items())}) which will be deleted too." if content else ""
        if not messagebox.askyesno("Delete book?", f"Delete \"{meta.get('full', sid)}\" ({sid}) and its file?{warning}", icon="warning"):
            return
        if self.app.is_dirty and not messagebox.askyesno("Unsaved changes", "Deleting a book also saves your unsaved changes in the Sources tab. Continue?"):
            return
        self.repo.delete_book(sid)
        self.app.mark_clean()
        self.app.on_books_changed()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("FaleriaTools - Source Manager")
        self.geometry("1050x640")
        self.minsize(900, 500)
        self.is_dirty = False

        self.repo = Repo()

        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True)
        self.tab_sources = SourcesTab(notebook, self)
        self.tab_books = BooksTab(notebook, self)
        notebook.add(self.tab_sources, text="Sources (enable / disable)")
        notebook.add(self.tab_books, text="Custom books")

        self.protocol("WM_DELETE_WINDOW", self.on_close)

    def mark_dirty(self):
        self.is_dirty = True

    def mark_clean(self):
        self.is_dirty = False

    def on_books_changed(self, select=None):
        self.tab_sources.refresh()
        self.tab_books.refresh()
        if select and self.tab_books.tree.exists(select):
            self.tab_books.tree.selection_set(select)
        else:
            self.tab_books.clear_form()

    def on_close(self):
        if self.is_dirty:
            answer = messagebox.askyesnocancel("Unsaved changes", "Save your changes before closing?")
            if answer is None:
                return
            if answer:
                self.repo.save_config()
        self.destroy()

# endregion


if __name__ == "__main__":
    App().mainloop()
