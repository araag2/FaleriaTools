"""
Entries based on another entry: 5etools' "_copy".

    {"name": "Riding Warhorse", "source": "FWL", "_copy": {"name": "Warhorse", "source": "FWL", "_mod": {...}}, "speed": {...}}

The site builds such an entry from its base: every key of the base that the copy doesn't set, then the copy's own keys
(`null` removes a key), then the `_mod` changes (add / replace / remove single traits and actions, replace text, ...).
`resolve` does the same in Python (a port of `DataUtil.generic.copyApplier` in js/utils.js, for the modes official
creatures use), so the editor can show the full stat block. `make_copy` goes the other way: from an edited stat block
back to an entry that stores only what differs from its base, so changes to the base still show up in the copy.

Stdlib only. Shared by faleria_content.py and the tests.
"""

import copy
import math
import re

# Keys a copy only gets from its base when "_preserve" asks for them (DataUtil.generic._MERGE_REQUIRES_PRESERVE_BASE,
# plus DataUtil.monster._MERGE_REQUIRES_PRESERVE)
PRESERVE_BASE = {"page", "otherSources", "referenceSources", "srd", "srd52", "basicRules", "basicRules2024", "reprintedAs", "hasFluff",
                 "hasFluffImages", "hasToken", "tokenCredit", "tokenCustom", "foundryTokenScale", "altArt", "_versions"}
PRESERVE = {"monster": PRESERVE_BASE | {"legendaryGroup", "environment", "soundClip", "variant", "dragonCastingColor", "familiar"}}

# Lists of named blocks a "*" mod applies to (DataUtil.generic.COPY_ENTRY_PROPS)
COPY_ENTRY_PROPS = ["action", "bonus", "reaction", "trait", "legendary", "mythic", "variant", "spellcasting",
                    "actionHeader", "bonusHeader", "reactionHeader", "legendaryHeader", "mythicHeader"]
# Lists of named blocks `make_copy` changes one block at a time (the others are stored whole when they differ)
NAMED_LISTS = ["trait", "action", "bonus", "reaction", "legendary", "mythic"]

RUNTIME_KEYS = {"_isCopy", "_copy_templates"}  # added by the site while resolving; never stored

SKILL_ABILITY = {"athletics": "str", "acrobatics": "dex", "sleight of hand": "dex", "stealth": "dex", "arcana": "int", "history": "int",
                 "investigation": "int", "nature": "int", "religion": "int", "animal handling": "wis", "insight": "wis", "medicine": "wis",
                 "perception": "wis", "survival": "wis", "deception": "cha", "intimidation": "cha", "performance": "cha", "persuasion": "cha"}


class CopyError(Exception):
    """The entry can't be resolved here: its base is missing, or it uses a change this editor doesn't know."""


# region Helpers

def _get(obj, path):
    for key in path:
        if not isinstance(obj, dict) or key not in obj:
            return None
        obj = obj[key]
    return obj


def _set(obj, path, val):
    for key in path[:-1]:
        if not isinstance(obj.get(key), dict):
            obj[key] = {}
        obj = obj[key]
    obj[path[-1]] = val


def _delete(obj, path):
    parent = _get(obj, path[:-1]) if len(path) > 1 else obj
    if isinstance(parent, dict):
        parent.pop(path[-1], None)


def _as_list(v):
    return v if isinstance(v, list) else [v]


def _walk_strings(obj, fn):
    if isinstance(obj, str):
        return fn(obj)
    if isinstance(obj, list):
        return [_walk_strings(x, fn) for x in obj]
    if isinstance(obj, dict):
        return {k: _walk_strings(v, fn) for k, v in obj.items()}
    return obj


def split_by_tags(text):
    """Renderer.splitByTags: plain text and whole {@tag ...} / {=...} parts, in order."""
    out, cur, depth, i = [], "", 0, 0
    while i < len(text):
        ch = text[i]
        nxt = text[i + 1] if i + 1 < len(text) else ""
        if ch == "{":
            if nxt not in ("@", "="):
                cur += "{"
            elif depth > 0:
                depth += 1
                cur += "{"
            else:
                depth = 1
                if cur:
                    out.append(cur)
                cur = "{" + nxt
                i += 1
        elif ch == "}":
            cur += "}"
            if depth:
                depth -= 1
                if not depth:
                    if cur:
                        out.append(cur)
                    cur = ""
        else:
            cur += ch
        i += 1
    if cur:
        out.append(cur)
    return out


def js_regex(pattern, flags=""):
    """A JavaScript regex as a Python one (named groups differ; \\w, \\d and \\b are ASCII-only in JS)."""
    unknown = set(flags or "") - {"i", "g", "m", "s"}
    if unknown:
        raise CopyError(f"Unsupported regex flags: {''.join(sorted(unknown))}")
    py = re.sub(r"\(\?<([A-Za-z_]\w*)>", r"(?P<\1>", pattern)
    py = re.sub(r"\\k<([A-Za-z_]\w*)>", r"(?P=\1)", py)
    f = re.ASCII
    if "i" in (flags or ""):
        f |= re.IGNORECASE
    if "m" in (flags or ""):
        f |= re.MULTILINE
    if "s" in (flags or ""):
        f |= re.DOTALL
    try:
        return re.compile(py, f)
    except re.error as ex:
        raise CopyError(f"Unsupported regex {pattern!r}: {ex}") from ex


def js_replacement(with_str):
    """A JavaScript replacement string ($1, $&, $<name>, $$) as a function for re.sub."""
    def repl(m):
        out, i = [], 0
        while i < len(with_str):
            ch = with_str[i]
            if ch == "$" and i + 1 < len(with_str):
                nxt = with_str[i + 1]
                if nxt == "$":
                    out.append("$")
                    i += 2
                    continue
                if nxt == "&":
                    out.append(m.group(0))
                    i += 2
                    continue
                if nxt == "<":
                    end = with_str.find(">", i)
                    if end != -1 and with_str[i + 2:end] in m.re.groupindex:
                        out.append(m.group(with_str[i + 2:end]) or "")
                        i = end + 1
                        continue
                if nxt.isdigit():
                    two = with_str[i + 1:i + 3]
                    if len(two) == 2 and two.isdigit() and 0 < int(two) <= m.re.groups:
                        out.append(m.group(int(two)) or "")
                        i += 3
                        continue
                    if 0 < int(nxt) <= m.re.groups:
                        out.append(m.group(int(nxt)) or "")
                        i += 2
                        continue
            out.append(ch)
            i += 1
        return "".join(out)
    return repl


def _cr_number(cr):
    if isinstance(cr, dict):
        cr = cr.get("cr")
    if cr is None or cr == "Unknown":
        return None
    if isinstance(cr, str) and "/" in cr:
        a, b = cr.split("/", 1)
        return int(a) / int(b)
    return float(cr)


def _pb(cr):
    n = _cr_number(cr)
    if n is None:
        return 0
    return 2 if n < 5 else math.ceil(n / 4) + 1


def _js_num(n):
    return int(n) if float(n).is_integer() else n


def _signed(total):
    return f"+{total}" if total >= 0 else total

# endregion


# region Mods (DataUtil.generic.copyApplier._doMod_*)

def _mod_replace_txt(ent, path, mi):
    ents = _get(ent, path)
    if not ents:
        return
    if not isinstance(ents, list):
        raise CopyError(f"replaceTxt on a non-list ({'.'.join(path)})")
    rx = js_regex(mi["replace"], mi.get("flags"))
    repl = js_replacement(mi["with"])

    def handler(s):
        if mi.get("tagInsensitive"):
            return rx.sub(repl, s)
        return "".join(part if part.startswith("{@") else rx.sub(repl, part) for part in split_by_tags(s))

    props = mi.get("props") or [None, "entries", "headerEntries", "footerEntries"]
    if None in props:
        _set(ent, path, [handler(x) if isinstance(x, str) else x for x in ents])
    for e in ents:
        if not isinstance(e, dict):
            continue
        for prop in props:
            if prop is not None and e.get(prop):
                e[prop] = _walk_strings(e[prop], handler)


def _mod_replace_arr(ent, path, mi, must=True):
    items = _as_list(mi["items"])
    lst = _get(ent, path)
    if not lst:
        if must:
            raise CopyError(f"Could not find \"{'.'.join(path)}\" to replace in")
        return False
    rep = mi["replace"]
    ix = -1
    if isinstance(rep, dict) and rep.get("regex"):
        rx = js_regex(rep["regex"], rep.get("flags"))
        for i, it in enumerate(lst):
            if isinstance(it, dict) and it.get("name"):
                if rx.search(it["name"]):
                    ix = i
                    break
            elif isinstance(it, str) and rx.search(it):
                ix = i
                break
    elif isinstance(rep, dict) and rep.get("index") is not None:
        ix = rep["index"]
    else:
        for i, it in enumerate(lst):
            if (it.get("name") == rep) if isinstance(it, dict) and it.get("name") else it == rep:
                ix = i
                break
    if ix != -1:
        lst[ix:ix + 1] = copy.deepcopy(items)
        return True
    if must:
        raise CopyError(f"Could not find \"{rep}\" in \"{'.'.join(path)}\" to replace")
    return False


def _mod_remove_arr(ent, path, mi):
    lst = _get(ent, path)
    if "names" in mi:
        for name in _as_list(mi["names"]):
            ix = next((i for i, it in enumerate(lst or []) if isinstance(it, dict) and it.get("name") == name), -1)
            if ix != -1:
                del lst[ix]
            elif not mi.get("force"):
                raise CopyError(f"Could not find \"{name}\" in \"{'.'.join(path)}\" to remove")
    elif "items" in mi:
        for item in _as_list(mi["items"]):
            ix = next((i for i, it in enumerate(lst or []) if not isinstance(it, (dict, list)) and type(it) is type(item) and it == item), -1)
            if ix == -1:
                raise CopyError(f"Could not find {item!r} in \"{'.'.join(path)}\" to remove")
            del lst[ix]
    else:
        raise CopyError("removeArr needs \"names\" or \"items\"")


def _mod_add_senses(ent, mi):
    senses = ent.setdefault("senses", [])
    for sense in _as_list(mi["senses"]):
        rx = re.compile(f"{sense['type']} (\\d+)", re.IGNORECASE)
        for i, s in enumerate(senses):
            m = rx.search(s)
            if m:
                if int(m.group(1)) < sense["range"]:
                    senses[i] = f"{sense['type']} {sense['range']} ft."
                break
        else:
            senses.append(f"{sense['type']} {sense['range']} ft.")


def _mod_add_bonuses(ent, key, items, ability_of):
    tgt = ent.setdefault(key, {})
    for name, mode in items.items():
        score = ent.get(ability_of(name))
        if not isinstance(score, int):
            raise CopyError(f"No {ability_of(name)} score to add {name}")
        total = mode * _pb(ent.get("cr")) + math.floor((score - 10) / 2)
        if tgt.get(name) is not None:
            if float(tgt[name]) < total:
                tgt[name] = _signed(total)
        else:
            tgt[name] = _signed(total)


def _apply_mod(ent, path, mi):
    if isinstance(mi, str):
        if mi == "remove":
            _delete(ent, path)
            return
        raise CopyError(f"Unsupported change \"{mi}\"")
    mode = mi.get("mode")
    if mode == "appendStr":
        old = _get(ent, path)
        _set(ent, path, f"{old}{mi.get('joiner', '')}{mi['str']}" if old else mi["str"])
    elif mode == "replaceTxt":
        _mod_replace_txt(ent, path, mi)
    elif mode in ("prependArr", "appendArr"):
        items, old = copy.deepcopy(_as_list(mi["items"])), _get(ent, path)
        _set(ent, path, (items + old if mode == "prependArr" else old + items) if old else items)
    elif mode == "appendIfNotExistsArr":
        items, old = copy.deepcopy(_as_list(mi["items"])), _get(ent, path)
        _set(ent, path, old + [x for x in items if x not in old] if old else items)
    elif mode == "replaceArr":
        _mod_replace_arr(ent, path, mi)
    elif mode == "replaceOrAppendArr":
        if not _mod_replace_arr(ent, path, mi, must=False):
            old, items = _get(ent, path), copy.deepcopy(_as_list(mi["items"]))
            _set(ent, path, old + items if old else items)
    elif mode == "insertArr":
        lst = _get(ent, path)
        if lst is None:
            raise CopyError(f"Could not find \"{'.'.join(path)}\" to insert into")
        ix = mi["index"] if mi["index"] != -1 else len(lst)
        lst[ix:ix] = copy.deepcopy(_as_list(mi["items"]))
    elif mode == "removeArr":
        _mod_remove_arr(ent, path, mi)
    elif mode == "renameArr":
        lst = _get(ent, path)
        if not lst:
            raise CopyError(f"Could not find \"{'.'.join(path)}\" to rename in")
        for r in _as_list(mi["renames"]):
            found = next((x for x in lst if isinstance(x, dict) and x.get("name") == r["rename"]), None)
            if not found:
                raise CopyError(f"Could not find \"{r['rename']}\" to rename")
            found["name"] = r["with"]
    elif mode == "setProp":
        full = (mi["prop"].split(".") if mi.get("prop") else [])
        if path and path != ["*"]:
            full = path + full
        _set(ent, full, copy.deepcopy(mi["value"]))
    elif mode == "scalarAddProp":
        tgt = _get(ent, path)
        if not tgt:
            return
        for k in (list(tgt) if mi["prop"] == "*" else [mi["prop"]]):
            try:
                out = float(tgt[k]) + mi["scalar"]
            except (KeyError, TypeError, ValueError) as ex:
                raise CopyError(f"Can't add to \"{k}\"") from ex
            out = _js_num(out)
            tgt[k] = f"{'+' if out >= 0 else ''}{out}" if isinstance(tgt[k], str) else out
    elif mode == "addSenses":
        _mod_add_senses(ent, mi)
    elif mode == "addSaves":
        _mod_add_bonuses(ent, "save", mi["saves"], lambda k: k)
    elif mode == "addSkills":
        _mod_add_bonuses(ent, "skill", mi["skills"], lambda k: SKILL_ABILITY.get(k, ""))
    else:
        raise CopyError(f"Unsupported change \"{mode}\"")


def _apply_mods(ent, mods):
    order = {"_": 0, "*": 1}
    for prop, infos in sorted(mods.items(), key=lambda kv: order.get(kv[0], -1)):
        props = COPY_ENTRY_PROPS if prop == "*" else [None] if prop == "_" else [prop]
        for p in props:
            path = p.split(".") if p else []
            for mi in _as_list(infos):
                if not path and not (isinstance(mi, dict) and mi.get("mode") in ("addSenses", "addSaves", "addSkills", "setProp")):
                    raise CopyError(f"Unsupported change for the whole entry: {mi!r}")
                _apply_mod(ent, path, mi)

# endregion


def _find_template(templates, name, source):
    name, source = str(name or "").lower().strip(), str(source or "").lower().strip()
    return next((t for t in templates if str(t.get("name", "")).lower().strip() == name and str(t.get("source", "")).lower().strip() == source), None)


def resolve(ent, lookup, templates=(), prop="monster", _depth=0):
    """
    The full entry the site shows for `ent`: itself if it isn't a copy.
    `lookup(name, source)` returns the raw base entry (or None); `templates` are monster templates ({name, source, apply}).
    Raises CopyError if the base is missing or the copy uses something this port doesn't handle.
    """
    if not isinstance(ent, dict) or "_copy" not in ent:
        return copy.deepcopy(ent)
    if _depth > 20:
        raise CopyError("Copies of copies go too deep (a loop?).")
    meta = copy.deepcopy(ent["_copy"])
    if not isinstance(meta, dict) or not meta.get("name") or not meta.get("source"):
        raise CopyError("\"_copy\" needs a name and a source.")
    base_raw = lookup(meta["name"], meta["source"])
    if base_raw is None:
        raise CopyError(f"Can't find the base \"{meta['name']}\" ({meta['source']}).")
    base = resolve(base_raw, lookup, templates, prop, _depth + 1)
    if "<$" in str(meta.get("_mod", "")):
        raise CopyError("Uses variables (<$...$>) in its changes.")

    mods = {k: list(_as_list(v)) for k, v in (meta.get("_mod") or {}).items()}
    roots = []
    for ref in meta.get("_templates") or []:
        tmpl = _find_template(templates, ref.get("name"), ref.get("source"))
        if tmpl is None:
            raise CopyError(f"Can't find the template \"{ref.get('name')}\" ({ref.get('source')}).")
        tmpl = resolve(tmpl, lambda n, s: _find_template(templates, n, s), (), "monsterTemplate", _depth + 1)  # templates can copy templates
        apply = copy.deepcopy(tmpl.get("apply") or {})
        if "<$" in str(apply):
            raise CopyError(f"The template \"{tmpl['name']}\" uses variables (<$...$>).")
        for k, v in (apply.get("_mod") or {}).items():
            mods[k] = mods.get(k, []) + list(_as_list(v))
        if apply.get("_root"):
            roots.append(apply["_root"])

    out = {k: copy.deepcopy(v) for k, v in ent.items() if k != "_copy"}
    own = set(ent)
    preserve, keep = PRESERVE.get(prop, PRESERVE_BASE), meta.get("_preserve") or {}
    for k, v in base.items():
        if k in out and out[k] is None:
            del out[k]
        elif out.get(k) is None:
            if k in preserve and not (keep.get("*") or keep.get(k)):
                continue
            out[k] = copy.deepcopy(v)
    for root in roots:
        for k, v in root.items():
            if k not in own:
                out[k] = copy.deepcopy(v)
    _apply_mods(out, mods)
    # Runtime tags go; a null key shows the same as a missing one
    return {k: v for k, v in out.items() if k not in RUNTIME_KEYS and v is not None}


def _named_index(lst):
    """{name: block} if every block is a dict with a unique name, else None."""
    if not isinstance(lst, list) or not all(isinstance(x, dict) and isinstance(x.get("name"), str) and x["name"] for x in lst):
        return None
    names = [x["name"] for x in lst]
    return dict(zip(names, lst)) if len(set(names)) == len(names) else None


def _list_mods(old, new):
    """`_mod` changes that turn the named-block list `old` into `new`, or None if that needs reordering."""
    old_ix, new_ix = _named_index(old), _named_index(new)
    if old_ix is None or new_ix is None:
        return None
    mods = []
    removed = [n for n in old_ix if n not in new_ix]
    if removed:
        mods.append({"mode": "removeArr", "names": removed[0] if len(removed) == 1 else removed})
    kept = [x for x in old if x["name"] in new_ix]
    for x in kept:
        if new_ix[x["name"]] != x:
            mods.append({"mode": "replaceArr", "replace": x["name"], "items": new_ix[x["name"]]})
    if [n for n in new_ix if n in old_ix] != [x["name"] for x in kept]:
        return None  # reordered
    cur = len(kept)
    for i, x in enumerate(new):
        if x["name"] in old_ix:
            continue
        mods.append({"mode": "appendArr", "items": x} if i == cur else {"mode": "insertArr", "index": i, "items": x})
        cur += 1
    return mods


def make_copy(full, stored, lookup, templates=(), prop="monster"):
    """
    The entry to store for the edited stat block `full`, which is based on `stored["_copy"]`: only what differs from the base.
    Returns `stored` itself if nothing changed. Raises CopyError if the base can't be resolved.
    """
    full = {k: v for k, v in full.items() if k not in RUNTIME_KEYS and v is not None}
    if resolve(stored, lookup, templates, prop) == full:
        return stored
    meta = {k: copy.deepcopy(v) for k, v in stored["_copy"].items() if k != "_mod"}

    def build(old_mods):
        candidate = {"name": full.get("name"), "source": full.get("source"), "_copy": copy.deepcopy(meta)}
        if old_mods:
            candidate["_copy"]["_mod"] = copy.deepcopy(old_mods)
        view = resolve(candidate, lookup, templates, prop)
        for k in list(view) + [k for k in full if k not in view]:
            if k in ("name", "source") or view.get(k) == full.get(k):
                continue
            if k not in full:
                candidate[k] = None
                continue
            mods = _list_mods(view.get(k), full[k]) if k in NAMED_LISTS and k in view else None
            if mods:
                candidate["_copy"].setdefault("_mod", {}).setdefault(k, [])
                candidate["_copy"]["_mod"][k] = _as_list(candidate["_copy"]["_mod"][k]) + mods
            else:
                candidate[k] = copy.deepcopy(full[k])
        for k, v in list(candidate["_copy"].get("_mod", {}).items()):
            if isinstance(v, list) and len(v) == 1:
                candidate["_copy"]["_mod"][k] = v[0]
        return candidate

    old_mods = stored["_copy"].get("_mod")
    attempts = [lambda: build(old_mods)] if old_mods else []
    attempts.append(lambda: build(None))
    for attempt in attempts:
        try:
            candidate = attempt()
            if resolve(candidate, lookup, templates, prop) == full:
                return _ordered(candidate, stored)
        except CopyError:
            continue
    # Last resort: every differing key stored whole, on the plain base (templates would change those keys again)
    for keep_templates in (True, False):
        plain = {k: v for k, v in meta.items() if keep_templates or k != "_templates"}
        candidate = {"name": full.get("name"), "source": full.get("source"), "_copy": plain}
        try:
            base = resolve(candidate, lookup, templates, prop)
        except CopyError:
            continue
        for k in set(base) | set(full):
            if k not in ("name", "source") and base.get(k) != full.get(k):
                candidate[k] = copy.deepcopy(full[k]) if k in full else None
        if resolve(candidate, lookup, templates, prop) == full:
            return _ordered(candidate, stored)
    raise CopyError("These changes can't be stored as differences from the base.")


def _ordered(candidate, stored):
    """Keys in a stable order: name, source, _copy, then the stored entry's own order, then new keys."""
    order = ["name", "source", "_copy"] + [k for k in stored if k not in ("name", "source", "_copy")]
    return {k: candidate[k] for k in order + [k for k in candidate if k not in order] if k in candidate}
