"""
Tests for the FaleriaTools desktop applets. Run from anywhere:  python tools/test_faleria_tools.py

  1. The entries <-> text format round-trips.
  2. Every official spell, item and creature survives "open in the form, save without changes" unchanged.
  3. Form edits produce the expected JSON.
  4. Book / import operations work on a temporary copy (the real homebrew/ folder is never touched).
  5. Both tabs of the content editor, and hiding content, on a temporary homebrew folder and config file.
"""

import json
import sys
import tempfile
import tkinter as tk
from pathlib import Path
from tkinter import ttk

sys.path.insert(0, str(Path(__file__).resolve().parent))

import faleria_content as fc  # noqa: E402
from faleria_manager import REPO, read_json  # noqa: E402

FAILURES = []


def check(cond, msg):
    if not cond:
        FAILURES.append(msg)


def load_all(pattern, prop):
    out = []
    for path in sorted((REPO / "data").glob(pattern)):
        out += [e for e in (read_json(path) or {}).get(prop, []) if isinstance(e, dict)]
    return out


def walk_entries(obj):
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k in ("entries", "entriesHigherLevel") and isinstance(v, list):
                yield v
            yield from walk_entries(v)
    elif isinstance(obj, list):
        for v in obj:
            yield from walk_entries(v)


def test_entries_codec(all_ents):
    n_text = n_total = 0
    for ents in walk_entries(all_ents):
        n_total += 1
        text = fc.entries_to_text(ents)
        if text is None:
            continue
        n_text += 1
        back = fc.text_to_entries(text)
        check(back == ents, f"entries round-trip: {json.dumps(ents)[:200]}")
    print(f"  entries codec: {n_text}/{n_total} entries blocks shown as text, all round-trip")

    sample = "First paragraph\nwraps here.\n\n- one\n- two\n  continued\n\n## Section\nInside.\n\n- a"
    check(fc.text_to_entries(sample) == [
        "First paragraph wraps here.",
        {"type": "list", "items": ["one", "two continued"]},
        {"type": "entries", "name": "Section", "entries": ["Inside.", {"type": "list", "items": ["a"]}]},
    ], "entries parse sample")


def test_round_trip(root, form_cls, ents, label):
    nb = ttk.Notebook(root)
    form = form_cls(nb)
    n_custom = 0
    for e in ents:
        try:
            form.load(e)
            out = form.dump()
        except Exception as ex:  # noqa: BLE001
            check(False, f"{label} {e.get('name')} ({e.get('source')}): {type(ex).__name__}: {ex}")
            continue
        if out != e:
            diff = {k: (e.get(k), out.get(k)) for k in set(e) | set(out) if e.get(k) != out.get(k)}
            check(False, f"{label} {e.get('name')} ({e.get('source')}) changed: {json.dumps(diff)[:300]}")
        if fc.CUSTOM_LABEL in json.dumps([w.get() for w in _all_entries(form)]):
            n_custom += 1
    nb.destroy()
    print(f"  {label}: {len(ents)} round-trip unchanged ({n_custom} have a field shown as custom)")


def _all_entries(form):
    return [v for v in vars(form).values() if isinstance(v, (fc.Field, fc.Choice))]


def test_form_edits(root):
    nb = ttk.Notebook(root)

    # Spell: build a new spell entirely through the form
    form = fc.SpellForm(nb)
    form.load(fc.TYPES["spell"].template("FalTest"))
    form.f_name.set_text("Frost Lance")
    form.c_level.set_value(2)
    form.c_school.set_value("V")
    form.v_ritual.set(True)
    form.c_time.set_value("reaction")
    form._sync()
    form.f_trigger.set_text("which you take when a creature hits you")
    form.c_range.set_value("cone")
    form._sync()
    form.f_range_n.set_text("15")
    form.v_m.set(True)
    form._sync()
    form.f_material.set_text("a shard of ice")
    form.c_dur.set_value("minute")
    form._sync()
    form.f_dur_n.set_text("10")
    form.v_conc.set(True)
    form.v_classes[("Wizard", "PHB")].set(True)
    form.e_desc.text.delete("1.0", "end")
    form.e_desc.text.insert("1.0", "Deals {@damage 3d8} cold damage.\n\n- slows\n- chills")
    form.e_higher.text.insert("1.0", "More damage.")
    form.v_damage["cold"].set(True)
    form.v_saves["constitution"].set(True)
    out = form.dump()
    expected = {
        "name": "Frost Lance", "source": "FalTest", "level": 2, "school": "V", "meta": {"ritual": True},
        "time": [{"number": 1, "unit": "reaction", "condition": "which you take when a creature hits you"}],
        "range": {"type": "cone", "distance": {"type": "feet", "amount": 15}},
        "components": {"v": True, "s": True, "m": "a shard of ice"},
        "duration": [{"type": "timed", "duration": {"type": "minute", "amount": 10}, "concentration": True}],
        "classes": {"fromClassList": [{"name": "Wizard", "source": "PHB"}]},
        "entries": ["Deals {@damage 3d8} cold damage.", {"type": "list", "items": ["slows", "chills"]}],
        "entriesHigherLevel": [{"type": "entries", "name": "At Higher Levels", "entries": ["More damage."]}],
        "damageInflict": ["cold"], "savingThrow": ["constitution"],
    }
    check(out == expected, f"spell form edit: {json.dumps(out)}")

    # Bad number -> friendly error
    form.f_range_n.set_text("far")
    try:
        form.dump()
        check(False, "spell form: bad range accepted")
    except fc.FormError:
        pass

    # Item: wondrous -> melee weapon
    form = fc.ItemForm(nb)
    form.load(fc.TYPES["item"].template("FalTest"))
    form.c_cat.set_value("M")
    form._sync()
    form.c_wcat.set_value("martial")
    form.f_dmg1.set_text("1d8")
    form.c_dmgtype.set_value("S")
    form.v_props["V"].set(True)
    form.f_dmg2.set_text("1d10")
    form.f_bonus_weapon.set_text("+1")
    form.c_attune.set_value("by")
    form._sync()
    form.f_attune.set_text("by a paladin")
    form.f_value.set_text("1500.5")
    form.f_weight.set_text("3")
    out = form.dump()
    for key, val in (("type", "M"), ("weaponCategory", "martial"), ("dmg1", "1d8"), ("dmgType", "S"), ("property", ["V"]),
                     ("dmg2", "1d10"), ("bonusWeapon", "+1"), ("reqAttune", "by a paladin"), ("value", 150050), ("weight", 3)):
        check(out.get(key) == val, f"item form: {key} = {out.get(key)!r}, expected {val!r}")
    check("wondrous" not in out, "item form: wondrous should be removed")

    # Creature: stats + features
    form = fc.MonsterForm(nb)
    form.load(fc.TYPES["monster"].template("FalTest"))
    form.f_tags.set_text("elf, shapechanger")
    form.f_saves["dex"].set_text("+4")
    form.f_skills.set_text("perception +5, sleight of hand +6")
    form.f_senses.set_text("darkvision 60 ft.")
    form.f_resist.set_text("cold, fire")
    form.f_speeds["fly"].set_text("40")
    form.v_hover.set(True)
    form.c_cr.set_value("2")
    fe = form.features
    fe.v_section.set("trait")
    fe._on_section()
    fe.add()
    fe.f_name.set_text("Keen Sight")
    fe.e_entries.text.delete("1.0", "end")
    fe.e_entries.text.insert("1.0", "Advantage on sight checks.")
    out = form.dump()
    check(out["type"] == {"type": "humanoid", "tags": ["elf", "shapechanger"]}, f"monster type: {out['type']}")
    check(out["save"] == {"dex": "+4"}, f"monster save: {out.get('save')}")
    check(out["skill"] == {"perception": "+5", "sleight of hand": "+6"}, f"monster skill: {out.get('skill')}")
    check(out["speed"] == {"walk": 30, "fly": 40, "canHover": True}, f"monster speed: {out.get('speed')}")
    check(out["resist"] == ["cold", "fire"] and out["cr"] == "2", "monster resist/cr")
    check(out["trait"] == [{"name": "Keen Sight", "entries": ["Advantage on sight checks."]}], f"monster trait: {out.get('trait')}")
    check(out["action"][0]["name"] == "Club", "monster action kept")
    form.f_saves["dex"].set_text("4")
    try:
        form.dump()
        check(False, "monster form: bad save accepted")
    except fc.FormError:
        pass

    # Creature: summon-style stats (no CR, special HP, speed with a note), lair CR, environment
    form.load(fc.TYPES["monster"].template("FalTest"))
    form.c_cr.set_value(None)
    form.f_hp.set_text("")
    form.f_hp_formula.set_text("")
    form.f_hp_special.set_text("5 + five times your druid level")
    form.f_speeds["fly"].set_text("30 ft. (hover)")
    form.v_envs["forest"].set(True)
    form.f_planes.set_text("Feywild, abyss")
    out = form.dump()
    check("cr" not in out, f"monster: no CR expected, got {out.get('cr')!r}")
    check(out["hp"] == {"special": "5 + five times your druid level"}, f"monster special hp: {out.get('hp')}")
    check(out["speed"]["fly"] == {"number": 30, "condition": "(hover)"}, f"monster speed note: {out['speed']}")
    check(out["environment"] == ["forest", "planar, feywild", "planar, abyss"], f"monster environment: {out.get('environment')}")
    form.load(out)
    check(form.dump() == out and form.c_cr.get() == "None", "monster: summon stats reload as they were saved")
    form.f_hp.set_text("12")
    try:
        form.dump()
        check(False, "monster form: HP number and special text both accepted")
    except fc.FormError:
        pass
    form.f_hp.set_text("")
    form.c_cr.set_value("5")
    form.c_cr_lair.set_value("6")
    check(form.dump()["cr"] == {"cr": "5", "lair": "6"}, "monster lair CR")
    form.c_cr.set_value(None)
    try:
        form.dump()
        check(False, "monster form: lair CR without CR accepted")
    except fc.FormError:
        pass
    nb.destroy()

    # Copies of official creatures keep their token through a reference, never a "hasToken" of their own
    own = fc.make_own_version({"name": "Wildfire Spirit", "source": "TCE", "page": 40, "hasToken": True}, "FalTest")
    check(own == {"name": "Wildfire Spirit", "source": "FalTest", "token": {"name": "Wildfire Spirit", "source": "TCE"}}, f"own version token: {own}")
    print("  form edits: spell, item and creature forms produce the expected JSON")


def test_tokens_and_item_properties():
    """The creature form's token field, the item property form, and "Your properties" on weapons."""
    nb = ttk.Notebook(ROOT)
    form = fc.MonsterForm(nb)
    form.load(fc.TYPES["monster"].template("FalTest"))
    form._set_token("https://example.com/token.png")
    out = form.dump()
    check(out.get("tokenHref") == {"type": "external", "url": "https://example.com/token.png"}, f"token: {out.get('tokenHref')}")
    form.load({**out, "hasToken": True})
    check(form.dump() == {**out, "hasToken": True}, "token: unchanged entry stays as it is")
    form._set_token("")
    check(not any(k in form.dump() for k in ("tokenHref", "hasToken")), "token: Remove clears the token")
    stale = {**fc.TYPES["monster"].template("FalTest"), "hasToken": True}
    form.load(stale)
    check(form.dump() == stale and "hasToken" in form.l_token.cget("text"), "token: stale hasToken kept, with a hint")
    form._set_token("homebrew/images/me.png")
    out = form.dump()
    check("hasToken" not in out and out["tokenHref"]["url"] == "homebrew/images/me.png", "token: picking one replaces hasToken")

    form = fc.ItemPropertyForm(nb)
    form.load(fc.TYPES["itemProperty"].template("FalTest"))
    form.f_name.set_text("Silvered Edge")
    form.f_abbr.set_text("SV")
    form.e_desc.set_entries(["Counts as silvered."])
    out = form.dump()
    check(out == {"name": "Silvered Edge", "abbreviation": "SV", "source": "FalTest",
                  "entries": [{"type": "entries", "name": "Silvered Edge", "entries": ["Counts as silvered."]}]}, f"item property: {out}")
    form.f_abbr.set_text("S|V")
    try:
        form.dump()
        check(False, "item property: bad abbreviation accepted")
    except fc.FormError:
        pass
    check(fc.guess_prop(out) == "itemProperty", "item property: import recognises it")

    orig = fc.known_item_properties
    fc.known_item_properties = lambda books=None: [("SV|FalTest", "Silvered Edge (FalTest)")]
    try:
        form = fc.ItemForm(nb)
        sword = {"name": "Test Sword", "source": "FalTest", "type": "M", "rarity": "none", "weaponCategory": "martial", "dmg1": "1d8",
                 "dmgType": "S", "property": ["V", "sv|faltest"], "dmg2": "1d10"}
        form.load(sword)
        check(form.dump() == sword, "item: custom property round-trips in the item's own spelling")
        check(form.v_my_props["sv|faltest"].get(), "item: custom property ticked")
        form.v_my_props["sv|faltest"].set(False)
        check(form.dump()["property"] == ["V"], "item: custom property unticked")
        form.v_my_props["sv|faltest"].set(True)
        form.v_props["F"].set(True)
        check(form.dump()["property"] == ["sv|faltest", "F", "V"], f"item: properties {form.dump()['property']}")
    finally:
        fc.known_item_properties = orig
    nb.destroy()
    print("  tokens + item properties: token field, property form, custom properties on weapons OK")


def test_copies():
    """Creatures based on another ("_copy"): resolved like the site, stored as differences, created / renamed / deleted in the app."""
    import copy as copylib
    import faleria_copy as fcp
    off = fc.official_monsters()
    look, tm = (lambda n, s: off.get((n.lower(), s.lower()))), fc.monster_templates()
    n_ok = n_kept = n_edit = 0
    for m in off.values():
        if "_copy" not in m:
            continue
        try:
            full = fcp.resolve(m, look, tm)
        except fcp.CopyError:
            continue
        n_ok += 1
        n_kept += fcp.make_copy(full, m, look, tm) is m
        new = copylib.deepcopy(full)
        new["name"] += " Variant"
        new["hp"] = {"average": 99, "formula": "9d10 + 54"}
        new.pop("languages", None)
        new["trait"] = (new.get("trait") or []) + [{"name": "Brand New", "entries": ["New trait."]}]
        if new.get("action") and isinstance(new["action"][0], dict):
            new["action"][0] = {**new["action"][0], "entries": ["Changed."]}
        try:
            n_edit += fcp.resolve(fcp.make_copy(new, m, look, tm), look, tm) == new
        except fcp.CopyError as ex:
            check(False, f"copy {m['name']}: {ex}")
    # 980 of the official copies resolve here; the site was checked to build all 980 the same way
    check(n_ok >= 950 and n_kept == n_ok and n_edit == n_ok, f"copies: {n_ok} resolved, {n_kept} kept unchanged, {n_edit} edits stored right")

    stored0 = {"name": "Riding Warhorse", "source": "FalTest", "_copy": {"name": "Warhorse", "source": "MM"}}
    full = fcp.resolve(stored0, look)
    full["speed"] = {"walk": 50}
    full["action"].append({"name": "Kick", "entries": ["Kick!"]})
    full["trait"] = [t for t in full["trait"] if t["name"] != "Trampling Charge"]
    stored = fcp.make_copy(full, stored0, look)
    check(stored == {"name": "Riding Warhorse", "source": "FalTest", "_copy": {"name": "Warhorse", "source": "MM", "_mod": {
        "trait": {"mode": "removeArr", "names": "Trampling Charge"},
        "action": {"mode": "appendArr", "items": {"name": "Kick", "entries": ["Kick!"]}}}}, "speed": {"walk": 50}}, f"copy diff: {stored}")
    check(fcp.split_by_tags("a {@b x {@i y}} c") == ["a ", "{@b x {@i y}}", " c"], "split_by_tags")

    with TempRepo() as repo:
        ROOT.withdraw()
        app = fc.App()
        app.withdraw()
        app.update()
        pane = app.custom
        pane.new_entry("monster")
        pane.new_based_on(base=("New Creature", "FalTest"))
        ed = pane.editor
        check(ed.form.c_cr.get() == "1/4" and "Based on New Creature" in ed.l_based.cget("text"), "copy: form shows the base's stats")
        ed.form.c_cr.set_value("5")
        check(pane.save_entry(), "copy: save")
        check(repo.book()["monster"][1] == {"name": "New Creature 2", "source": "FalTest", "_copy": {"name": "New Creature", "source": "FalTest"},
                                            "cr": "5"}, f"copy: only the change is stored: {repo.book()['monster'][1]}")
        check(repo.book()["_meta"].get("internalCopies") == ["monster"], "copy: book lists its internal copies")
        ed.nb.select(ed.nb.index("end") - 1)
        app.update()
        check(json.loads(ed.json_text.get("1.0", "end")) == repo.book()["monster"][1], "copy: JSON tab shows what is stored")
        ed.nb.select(0)
        app.update()

        pane.new_based_on(base=("Warhorse", "MM"))
        check(repo.book()["_meta"].get("dependencies") == {"monster": ["MM"]}, f"copy: dependencies {repo.book()['_meta'].get('dependencies')}")
        check(repo.book()["monster"][2].get("token") == {"name": "Warhorse", "source": "MM"}, "copy: official base's token reused")

        # Insert an ability from another creature: the dialog finds it, the copy stores it as an addition
        feats = pane.editor.form.features
        check(feats.lookup is pane.editor.lookup, "abilities: the form uses the editor's lookup")
        abilities = feats.lookup.abilities()
        check(any(a["yours"] and a["creature"] == "New Creature" for a in abilities), "abilities: your creatures' blocks are offered")
        dialog = fc.AbilityDialog(app, abilities, "trait")
        dialog.v_search.set("pack tactics wolf")
        app.update()
        check(dialog.shown and all(a["section"] == "trait" for a in dialog.shown), f"abilities: filter {len(dialog.shown)}")
        dialog.ok()
        check(dialog.result and dialog.result[0]["name"] == "Pack Tactics", f"abilities: picked {dialog.result}")
        feats.v_section.set("trait")
        feats._on_section()
        n_traits = len(feats._items())
        feats.insert_blocks(dialog.result)
        check(len(feats._items()) == n_traits + 1 and feats.f_name.get_text() == "Pack Tactics", "abilities: inserted and selected")
        check(pane.save_entry(), "abilities: save")
        mod = repo.book()["monster"][2]["_copy"].get("_mod", {})
        check(mod.get("trait", {}).get("mode") == "appendArr" and mod["trait"]["items"]["name"] == "Pack Tactics",
              f"abilities: stored as an addition: {mod}")

        pane.open_entry("monster", 0)  # rename the base: its copy follows
        pane.editor.form.f_name.set_text("Base Beast")
        check(pane.save_entry(), "copy: rename base")
        check(repo.book()["monster"][1]["_copy"]["name"] == "Base Beast", "copy: follows its renamed base")

        asked = []
        fc.messagebox.askyesno, orig_ask = (lambda title, msg, **k: asked.append(msg) or False), fc.messagebox.askyesno
        try:
            pane.open_entry("monster", 0)
            pane.delete_entry()
        finally:
            fc.messagebox.askyesno = orig_ask
        check(asked and "based on it" in asked[0] and len(repo.book()["monster"]) == 3, "copy: deleting a base warns")
        app.destroy()
    print(f"  copies: {n_ok} official copies resolve and store edits as differences; create / edit / rename base OK")


def test_bonus_versions():
    flail = {"name": "Flail", "source": "FalTest", "rarity": "none", "type": "M", "value": 1000, "dmg1": "1d8", "dmgType": "B",
             "weaponCategory": "martial", "entries": ["A ball on a chain."]}
    v2 = fc.make_bonus_version(flail, 2)
    check(v2 == {"name": "+2 Flail", "source": "FalTest", "rarity": "rare", "type": "M", "dmg1": "1d8", "dmgType": "B", "weaponCategory": "martial",
                 "bonusWeapon": "+2", "entries": ["You have a +2 bonus to attack and damage rolls made with this magic weapon.", "A ball on a chain."]},
          f"+2 weapon: {v2}")
    check(fc.make_bonus_version(fc.make_bonus_version(flail, 1), 2) == v2, "+2 from +1 is the same as +2 from the plain item")
    check([fc.make_bonus_version({**flail, "rarity": "rare"}, n)["rarity"] for n in (1, 2, 3)] == ["very rare", "legendary", "legendary"], "rarity steps")
    check(fc.make_bonus_version({**flail, "rarity": "artifact"}, 1)["rarity"] == "artifact", "artifacts keep their rarity")
    shield = fc.make_bonus_version({"name": "Shield", "type": "S|XPHB", "ac": 2, "rarity": "none"}, 1)
    check(shield["bonusAc"] == "+1" and shield["entries"] == ["You have a +1 bonus to AC while holding this shield."], f"+1 shield: {shield}")
    amulet = fc.make_bonus_version({"name": "Amulet", "wondrous": True, "rarity": "common", "entries": ["x"]}, 3)
    check((amulet["bonusSpellAttack"], amulet["bonusSpellSaveDc"], amulet["rarity"]) == ("+3", "+3", "very rare") and len(amulet["entries"]) == 2, f"+3 amulet: {amulet}")
    # Official +1 items turn into their official +2 counterparts (bonuses, rarity and the number in the text)
    items = {(i["name"], i["source"]): i for i in load_all("items.json", "item")}
    for name, src in (("Rod of the Pact Keeper", "XDMG"), ("Moon Sickle", "TCE"), ("Wand of the War Mage", "DMG"), ("Wraps of Unarmed Power", "XDMG")):
        got, want = fc.make_bonus_version(items["+1 " + name, src], 2), items["+2 " + name, src]
        check(all(got.get(k) == want.get(k) for k in ("name", "rarity", "entries", *fc.BONUS_KEYS)), f"+2 {name}: {got}")
    check(fc.bonus_name("Flail +1", 3) == "Flail +3" and fc.split_bonus_name("10-foot Pole") == (0, "10-foot Pole"), "bonus names")

    with TempRepo() as repo:
        ROOT.withdraw()
        app = fc.App()
        app.withdraw()
        app.update()
        pane = app.custom
        pane.new_entry("item")
        check(repo.book()["item"][0]["rarity"] == "common", "new items are common")
        pane.open_entry("item", fc.put_entity(pane.book, "item", 0, flail))
        ed = pane.editor
        check(not ed.is_dirty(), "versions: nothing ticked by default")
        for n in (1, 3):
            ed.v_versions[n].set(True)
        check(ed.is_dirty() and pane.save_entry(), "versions: save")
        names = lambda: [i["name"] for i in repo.book()["item"]]
        check(names() == ["Flail", "+1 Flail", "+3 Flail"], f"versions created: {names()}")
        check(ed.v_versions[1].get() and ed.cb_versions[1].instate(["disabled"]) and ed.cb_versions[2].instate(["!disabled"]) and not ed.is_dirty(),
              "versions: existing ones are locked")

        asked = []
        orig_ask = fc.messagebox.askyesnocancel
        try:
            for answer, dmg, expected in ((False, "1d10", "1d8"), (True, "2d6", "2d6"), (None, "1d4", "2d6")):
                fc.messagebox.askyesnocancel = lambda title, msg, **k: asked.append(msg) or answer
                ed.form.f_dmg1.set_text(dmg)
                check(pane.save_entry() == (answer is not None), f"versions: save answered {answer}")
                check([i["dmg1"] for i in repo.book()["item"][1:]] == [expected] * 2, f"versions: answered {answer}")
            check(len(asked) == 3 and "+1 Flail" in asked[0] and repo.book()["item"][0]["dmg1"] == "2d6", "versions: asks; cancel saves nothing")
            ed.revert()
            ed.form.f_value.set_text("99")  # versions have no price: nothing to ask
            check(pane.save_entry() and len(asked) == 3, "versions: no question if they aren't affected")
            pane.open_entry("item", 1)  # +1 Flail: only +2 can be added; editing it doesn't touch +3 (that follows the Flail)
            ed = pane.editor
            check([ed.cb_versions[n].instate(["!disabled"]) for n in (1, 2, 3)] == [False, True, False], "versions: offered on +1")
            ed.v_versions[2].set(True)
            ed.form.f_dmg1.set_text("3d6")
            check(pane.save_entry() and len(asked) == 3, "versions: +2 from +1")
            check([(i["name"], i["dmg1"], i["rarity"]) for i in repo.book()["item"][1:]] ==
                  [("+1 Flail", "3d6", "uncommon"), ("+3 Flail", "2d6", "very rare"), ("+2 Flail", "3d6", "rare")], f"versions: {repo.book()['item']}")
        finally:
            fc.messagebox.askyesnocancel = orig_ask
        app.destroy()
    print("  +1 / +2 / +3 versions: weapons, armor, others, official counterparts; create / update / cancel OK")


def test_nonmagical_resist():
    nb = ttk.Notebook(ROOT)
    form = fc.TYPES["monster"].form(nb)
    ent = fc.TYPES["monster"].template("FalTest")
    form.load(ent)
    form.v_nonmagical.set(True)
    check(form.dump()["resist"] == [fc.NONMAGICAL_RESIST], "nonmagical: added")
    form.f_resist.set_text("fire")
    check(form.dump()["resist"] == ["fire", fc.NONMAGICAL_RESIST], "nonmagical: next to others")
    form.load({**ent, "resist": ["cold", fc.NONMAGICAL_RESIST, "fire"]})
    check(form.v_nonmagical.get() and form.f_resist.get_text() == "cold, fire" and form.dump()["resist"][1] == fc.NONMAGICAL_RESIST, "nonmagical: shown")
    form.v_nonmagical.set(False)
    check(form.dump()["resist"] == ["cold", "fire"], "nonmagical: removed")
    form.load({**ent, "resist": ["bludgeoning", "piercing and slashing from non-magical weapons", "cold"]})  # typed by hand
    form.cb_nonmagical.invoke()
    check(form.dump()["resist"] == ["cold", fc.NONMAGICAL_RESIST], f"nonmagical: replaces the typed one: {form.dump()['resist']}")
    nb.destroy()
    print("  nonmagical resistance: add / show / remove / replace typed text OK")


def test_mundane_items_listed():
    with TempRepo() as repo:
        ROOT.withdraw()
        app = fc.App()
        app.withdraw()
        pane = app.official
        pane.ensure_loaded()
        pane.open_source("XPHB")
        tree = pane.tree
        groups = tree.get_children()
        names = [tree.item(i, "text") for i in tree.get_children("g|item")]
        check("g|baseitem" not in groups and "Dagger" in names and names == sorted(names, key=str.lower), "mundane items are listed under Items")
        n_all = sum(len(v) for v in pane.groups().values())
        check(sum(len(tree.get_children(g)) for g in groups) == n_all, "every entry is listed")
        pane.c_type.set_value("item")
        pane._on_type_filter()
        check(len(tree.get_children("g|item")) == len(names), "the Items filter includes mundane items")
        pane.set_section_hidden("item", True)
        check({(r["category"], r.get("name")) for r in repo.config()["disabledEntries"]} == {("item", None), ("baseitem", None)}, "hide all items: both kinds")
        check("all hidden" in str(tree.item("g|item", "values")), "heading shows all hidden")
        pane.set_section_hidden("item", False)
        check(not repo.config().get("disabledEntries"), "show all items again")
        app.destroy()
    print("  official list: mundane items under Items, hide / show both OK")


def test_book_and_import():
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "FalTest.json"
        path.write_text(json.dumps({"_meta": {"sources": [{"json": "FalTest", "full": "Test", "abbreviation": "FT", "version": "1.0.0"}],
                                              "dateAdded": 0, "dateLastModified": 0, "edition": "classic"}}), encoding="utf-8")
        book = fc.Book(path)
        check(book.props() == [], "empty book has no props")
        book.items("spell").append(fc.TYPES["spell"].template(book.id))
        check(book.unique_name("spell", "New Spell") == "New Spell 2", "unique name")
        book.save()
        reread = json.loads(path.read_text(encoding="utf-8"))
        check(reread["spell"][0]["name"] == "New Spell" and reread["_meta"]["dateLastModified"] > 0, "book saved")
        check(b"\r\n" not in path.read_bytes() and path.read_bytes().endswith(b"}\n"), "LF + trailing newline")

        # import: single entity, list, whole file
        goblin = next(e for e in load_all("bestiary/bestiary-mm.json", "monster") if e["name"] == "Goblin")
        pairs = fc.parse_import(json.dumps(goblin), None, "FalTest")
        check(pairs[0][0] == "monster" and pairs[0][1]["source"] == "FalTest" and "page" not in pairs[0][1] and "hasToken" not in pairs[0][1],
              "import single monster")
        pairs = fc.parse_import(json.dumps({"spell": [{"name": "A", "source": "X", "level": 1, "school": "V"}], "item": [{"name": "B"}]}), None, "FalTest")
        check([p for p, _ in pairs] == ["spell", "item"], "import homebrew file")
        pairs = fc.parse_import(json.dumps([{"name": "Lucky", "entries": ["x"]}]), "feat", "FalTest", set_source=False)
        check(pairs == [("feat", {"name": "Lucky", "entries": ["x"]})], "import list with chosen type, keep source")
        for bad in ("{", "[{\"entries\": []}]", "{\"name\": \"Mystery\"}"):
            try:
                fc.parse_import(bad, None, "FalTest")
                check(False, f"import should fail: {bad}")
            except fc.FormError:
                pass

        # Every new-entry template can be shown in its form and saved unchanged
        root_nb = ttk.Notebook(ROOT)
        for prop, info in fc.TYPES.items():
            ent = info.template("FalTest")
            form = info.form(root_nb)
            form.load(ent)
            check(form.dump() == ent, f"template round-trip: {prop}")
        root_nb.destroy()
    print("  book + import: create/save/import/templates OK")


class TempRepo:
    """Point both apps at a temporary homebrew folder and config file holding one empty book, FalTest."""

    def __enter__(self):
        self._tmp = tempfile.TemporaryDirectory()
        tmp = self.path = Path(self._tmp.name)
        (tmp / "index.json").write_text(json.dumps({"toImport": ["FalTest.json"]}), encoding="utf-8")
        (tmp / "FalTest.json").write_text(json.dumps({"_meta": {"sources": [{"json": "FalTest", "full": "Test Book", "version": "1.0.0"}],
                                                                "dateAdded": 0, "dateLastModified": 0, "edition": "classic"}}), encoding="utf-8")
        (tmp / "config.json").write_text(json.dumps({"disabledSources": [], "faleriaSources": ["FalTest"]}), encoding="utf-8")
        self._old = fc.BREW_DIR, fc.BREW_INDEX_PATH, fc.CONFIG_PATH
        fc.BREW_DIR, fc.BREW_INDEX_PATH, fc.CONFIG_PATH = tmp, tmp / "index.json", tmp / "config.json"
        return self

    def config(self):
        return json.loads((self.path / "config.json").read_text(encoding="utf-8"))

    def book(self):
        return json.loads((self.path / "FalTest.json").read_text(encoding="utf-8"))

    def __exit__(self, *exc):
        fc.BREW_DIR, fc.BREW_INDEX_PATH, fc.CONFIG_PATH = self._old
        self._tmp.cleanup()


def test_app_smoke():
    """Open the real window against a temporary homebrew folder and click through the main actions."""
    with TempRepo() as repo:
        ROOT.withdraw()
        app = fc.App()
        app.withdraw()
        app.update()
        pane = app.custom
        check(pane.book and pane.book.id == "FalTest", "app opened the book")
        for prop in fc.TYPES:
            pane.new_entry(prop)
            app.update()
        check(len(pane.tree.get_children()) == len(fc.TYPES), f"tree groups: {len(pane.tree.get_children())}")

        # Edit an entry through the JSON tab and save
        pane.open_entry("spell", 0)
        ed = pane.editor
        ed.nb.select(ed.nb.index("end") - 1)
        app.update()
        ent = json.loads(ed.json_text.get("1.0", "end"))
        ent["name"] = "Edited Spell"
        ed.json_text.delete("1.0", "end")
        ed.json_text.insert("1.0", json.dumps(ent))
        check(ed.is_dirty(), "editor dirty after JSON edit")
        check(pane.save_entry(), "save entry")
        ed.nb.select(0)  # back to the form: picks up the JSON
        app.update()
        check(ed.form.f_name.get_text() == "Edited Spell", "form picked up JSON edit")
        check(not ed.is_dirty(), "editor clean after save")

        pane.duplicate_entry()
        app.update()
        names = sorted(e["name"] for e in pane.book.data["spell"])
        check(names == ["Edited Spell", "Edited Spell (copy)"], f"duplicate: {names}")
        saved = repo.book()
        check(len(saved["spell"]) == 2 and len(saved["monster"]) == 1, "file on disk updated")

        # Hide an entry of my book, rename it (stays hidden), then delete it (row removed)
        pane.open_entry("spell", 1)
        pane.editor.v_shown.set(False)
        pane.editor._toggle_shown()
        check(repo.config().get("disabledEntries") == [{"category": "spell", "source": "FalTest", "name": "Edited Spell (copy)"}],
              f"hide custom entry: {repo.config().get('disabledEntries')}")
        check(pane.tree.item("e|spell|1", "values")[0] == "hidden", "tree shows the entry as hidden")
        pane.editor.form.f_name.set_text("Renamed")
        check(pane.save_entry(), "save renamed hidden entry")
        check(repo.config()["disabledEntries"][0]["name"] == "Renamed", "hidden entry stays hidden when renamed")
        fc.messagebox.askyesno, orig_ask = (lambda *a, **k: True), fc.messagebox.askyesno
        try:
            pane.open_entry("spell", 1)
            pane.delete_entry()
        finally:
            fc.messagebox.askyesno = orig_ask
        check(len(repo.book()["spell"]) == 1, "delete entry")
        check(repo.config()["disabledEntries"] == [], "deleting a hidden entry removes its row")
        check(repo.config()["faleriaSources"] == ["FalTest"], "other config keys kept")
        app.destroy()
    print("  app smoke test (My books): new / edit via JSON / save / duplicate / hide / rename / delete OK")


def test_hidden_content():
    """SiteConfig rows, related rows, and the official content index."""
    index = fc.OfficialIndex()
    phb = index.content["PHB"]
    check(len(phb["spell"]) > 300 and len(phb["class"]) == 12, f"index: PHB spells {len(phb.get('spell', []))}, classes {len(phb.get('class', []))}")
    check(any(fc.display_name("subrace", e) == "Elf (High)" for e in phb["subrace"]), "subrace display name")
    check(fc.subrace_name("Half-Elf (Variant)", "Aquatic") == "Half-Elf (Variant; Aquatic)", "subrace name with brackets")
    check(not any(p in phb for p in fc.FEATURE_PROPS), "features are not listed")
    check(any(sid == "PHB" and name in ("Player's Handbook", "Player's Handbook (2014)") for sid, name in index.books), "book names")

    fireball = next(e for e in phb["spell"] if e["name"] == "Fireball")
    view = index.view_entity("spell", fireball)
    check({"name": "Wizard", "source": "PHB"} in view["classes"]["fromClassList"] and "classes" not in fireball, "spell class lists filled in (copy only)")

    fighter = next(e for e in phb["class"] if e["name"] == "Fighter")
    rows = fc.related_rows("class", fighter, index.pool)
    check(len(rows) > 10 and all(r["category"] == "classFeature" and r["className"] == "Fighter" and "level" in r for r in rows), "class features")
    champion = next(e for e in phb["subclass"] if e["name"] == "Champion")
    check(fc.exclude_row("subclass", champion) == {"category": "subclass", "source": "PHB", "name": "Champion", "className": "Fighter",
                                                   "classSource": "PHB", "shortName": "Champion"}, "subclass row")
    check(len(fc.related_rows("subclass", champion, index.pool)) >= 4, "subclass features")
    elf = next(e for e in phb["race"] if e["name"] == "Elf")
    check({r["name"] for r in fc.related_rows("race", elf, index.pool)} >= {"Elf (High)", "Elf (Wood)"}, "race -> subraces")

    with TempRepo() as repo:
        site = fc.SiteConfig()
        check(site.hidden_reason("spell", fireball) is None, "shown by default")
        site.update(add_rows=[fc.exclude_row("spell", fireball)])
        check(site.hidden_reason("spell", fireball) == "entry", "entry hidden")
        site.update(add_rows=fc.section_rows("spell", "PHB"))
        check(site.hidden_reason("spell", fireball) == "section", "section hidden")
        site.update(add_sources=["PHB"])
        check(site.hidden_reason("spell", fireball) == "book", "book hidden")
        check(repo.config()["disabledSources"] == ["PHB"], "disabledSources written")
        site.update(remove_sources=["phb"], remove_rows=fc.section_rows("spell", "PHB") + [fc.exclude_row("spell", fireball)])
        check(site.hidden_reason("spell", fireball) is None and repo.config()["disabledEntries"] == [] and repo.config()["disabledSources"] == [],
              "everything shown again")
        check(fc.section_rows("subclass", "XGE") == [{"category": "subclass", "source": "XGE"}, {"category": "subclassFeature", "source": "XGE"}],
              "subclass section also hides its features")
    print("  hidden content: config rows, related rows, official index OK")


def test_official_pane():
    """"Official books" tab: hide a section / entries, and save your own version of an official spell."""
    with TempRepo() as repo:
        app = fc.App()
        app.withdraw()
        app.nb.select(app.official)
        app.update()
        pane = app.official
        check(pane.source == "PHB" and pane.tree.exists("g|spell"), "official tab opens the PHB")

        # A whole section
        pane.tree.selection_set("g|subclass")
        app.update()
        check(pane.panel is not None and pane.panel.section == "subclass", "section panel")
        pane.panel._set(True)
        rows = repo.config()["disabledEntries"]
        check({"category": "subclass", "source": "PHB"} in rows and {"category": "subclassFeature", "source": "PHB"} in rows, f"hide section: {rows}")
        check("hidden" in pane.tree.item("g|subclass", "values")[0], "section shown as hidden")
        pane.panel._set(False)
        check(repo.config()["disabledEntries"] == [], "show section")

        # Several entries at once
        spells = pane.groups()["spell"]
        iids = [f"e|spell|{i}" for i, e in enumerate(spells) if e["name"] in ("Fireball", "Wish")]
        pane.tree.selection_set(iids)
        app.update()
        check(pane.panel is not None and len(pane.panel.items) == 2, "multi-selection panel")
        pane.panel._set(True)
        check(sorted(r["name"] for r in repo.config()["disabledEntries"]) == ["Fireball", "Wish"], "hide selected entries")
        pane.panel._set(False)

        # Filters: 3rd-level evocation spells; the heading then stands for just those
        pane.c_type.set_value("spell")
        pane._on_type_filter()
        labels = [f.label for f, _ in pane.facet_choices]
        check(labels == ["Level", "School", "Class"], f"spell filters: {labels}")
        facets = dict((f.label, c) for f, c in pane.facet_choices)
        facets["Level"].set_value(3)
        facets["School"].set_value("V")
        pane.refresh_tree()
        listed = [pane.tree.item(i, "text") for i in pane.tree.get_children("g|spell")]
        expected = sorted((e["name"] for e in spells if e.get("level") == 3 and e.get("school") == "V"), key=str.lower)
        check(listed == expected and "Fireball" in listed, f"filtered list: {listed}")
        check(pane.tree.get_children("") == ("g|spell",), "type filter shows one section")
        pane.tree.selection_set("g|spell")
        app.update()
        check(pane.panel and pane.panel.section is None and len(pane.panel.items) == len(expected), "filtered heading = listed entries")
        check(pane.filter_description() == "3rd level, Evocation", f"filter description: {pane.filter_description()}")
        pane.panel._set(True)
        hidden = sorted(r["name"] for r in repo.config()["disabledEntries"])
        check(hidden == sorted(expected) and not any("name" not in r for r in repo.config()["disabledEntries"]), f"hide filtered: {hidden}")
        pane.c_status.set_value("hidden")
        facets["Level"].set_value(None)
        facets["School"].set_value(None)
        pane.refresh_tree()
        check(len(pane.tree.get_children("g|spell")) == len(expected), "status filter: hidden only")
        facets["Class"].set_value("Wizard")
        pane.refresh_tree()
        check(0 < len(pane.tree.get_children("g|spell")) < len(expected), "class filter")
        pane.clear_filters()
        check(len(pane.tree.get_children("")) > 5 and not pane.is_filtered(), "clear filters")

        # Quick toggles: double-click (toggle_entry) and Space (toggle_selected)
        idx_wish = next(i for i, e in enumerate(spells) if e["name"] == "Wish")
        pane.toggle_entry("spell", spells[idx_wish])
        check(any(r.get("name") == "Wish" for r in repo.config()["disabledEntries"]), "toggle hides")
        pane.toggle_entry("spell", spells[idx_wish])
        check(not any(r.get("name") == "Wish" for r in repo.config()["disabledEntries"]), "toggle shows again")
        pane.tree.selection_set(iids)  # Fireball + Wish: Fireball hidden, Wish shown -> Space hides both
        app.update()
        pane.toggle_selected()
        check({"Fireball", "Wish"} <= {r.get("name") for r in repo.config()["disabledEntries"]}, "space hides a mixed selection")
        pane.toggle_selected()
        check(not {"Fireball", "Wish"} & {r.get("name") for r in repo.config()["disabledEntries"]}, "space shows an all-hidden selection")
        app.site.update(remove_rows=repo.config()["disabledEntries"])
        check(repo.config()["disabledEntries"] == [], "reset")

        # Own version of Fireball
        idx = next(i for i, e in enumerate(spells) if e["name"] == "Fireball")
        pane.open_entry("spell", idx)
        ed = pane.editor
        check(ed.form.v_classes[("Wizard", "PHB")].get(), "official spell shows its classes")
        ed.form.f_name.set_text("Fireball")
        ed.form.c_level.set_value(4)
        check(ed.is_dirty(), "official editor dirty")
        orig_ask = fc.ask_copy_target
        fc.ask_copy_target = lambda app_, books, default, name, source_name: (books[0], True)
        try:
            check(pane.save_copy(), "save as my version")
        finally:
            fc.ask_copy_target = orig_ask
        app.update()
        mine = repo.book()["spell"]
        check(len(mine) == 1 and mine[0]["source"] == "FalTest" and mine[0]["level"] == 4 and "page" not in mine[0]
              and {"name": "Wizard", "source": "PHB"} in mine[0]["classes"]["fromClassList"], f"own version saved: {json.dumps(mine)[:300]}")
        check(repo.config()["disabledEntries"] == [{"category": "spell", "source": "PHB", "name": "Fireball"}], "original hidden")
        check(app.pane() is app.custom and app.custom.editor and app.custom.editor.saved["name"] == "Fireball", "my version opened in My books")
        check(not ed.is_dirty() and not ed.v_shown.get(), "official editor: edits dropped, shown as hidden")

        # Whole book toggle
        pane.open_source("XGE")
        pane.v_book_shown.set(False)
        pane.toggle_book()
        check(repo.config()["disabledSources"] == ["XGE"], "hide book")
        check(pane.c_book.get().endswith("hidden"), "book list marks hidden books")
        pane.v_book_shown.set(True)
        pane.toggle_book()
        check(repo.config()["disabledSources"] == [], "show book")
        app.destroy()
    print("  app smoke test (Official books): hide section / entries / book, save my version OK")


def test_subraces():
    """Subrace form (every official subrace round-trips), parent race choice, name clashes, and renaming a race."""
    subs = load_all("races.json", "subrace")
    nb = ttk.Notebook(ROOT)
    form = fc.SubraceForm(nb)
    bad = []
    for e in subs:
        form.load(e)
        if form.dump() != e:
            bad.append(f"{e.get('name')} ({e.get('raceName')})")
    check(not bad, f"subrace round-trip: {bad[:5]}")
    nb.destroy()
    check(fc.guess_prop({"name": "Sea", "raceName": "Elf", "raceSource": "PHB"}) == "subrace", "import detects subraces")

    with TempRepo() as repo:
        app = fc.App()
        app.withdraw()
        app.update()
        pane = app.custom
        pane.new_entry("race")
        pane.editor.form.f_name.set_text("Sylvan")
        check(pane.save_entry(), "save race")
        pane.new_entry("subrace")
        ed = pane.editor
        check(ed.form.c_race.get_value() == ("Sylvan", "FalTest"), f"new subrace defaults to the book's race: {ed.form.c_race.get_value()}")
        ed.form.f_name.set_text("High")
        app.update()
        check(ed.form.l_preview.cget("text") == 'Shown on the site as "Sylvan (High)".', f"preview: {ed.form.l_preview.cget('text')}")
        check(pane.save_entry(), "save subrace")

        # Same name under another race is fine; under the same race it is not
        pane.new_entry("subrace")
        pane.editor.form.f_name.set_text("High")
        pane.editor.form.c_race.set_value(("Elf", "PHB"))
        check(pane.save_entry(), "same subrace name under another race")
        check(repo.book()["subrace"][1]["raceName"] == "Elf" and repo.book()["subrace"][1]["raceSource"] == "PHB", "official parent saved")
        pane.new_entry("subrace")
        pane.editor.form.f_name.set_text("High")
        pane.editor.form.c_race.set_value(("Sylvan", "FalTest"))
        errors = []
        orig_err = fc.messagebox.showerror
        fc.messagebox.showerror = lambda *a, **k: errors.append(a)
        try:
            check(not pane.save_entry() and errors, "duplicate subrace under the same race refused")
        finally:
            fc.messagebox.showerror = orig_err
        pane.close_editor()

        # Hide "Sylvan (High)", then rename the race: the subrace follows and stays hidden
        idx = next(i for i, e in enumerate(pane.book.data["subrace"]) if e["raceName"] == "Sylvan" and e["name"] == "High")
        pane.set_entries_hidden([("subrace", pane.book.data["subrace"][idx])], True)
        check({"category": "race", "source": "FalTest", "name": "Sylvan (High)"} in repo.config()["disabledEntries"], "hide subrace")
        pane.open_entry("race", 0)
        pane.editor.form.f_name.set_text("Woodland")
        check(pane.save_entry(), "rename race")
        disk = repo.book()["subrace"]
        check(sum(1 for e in disk if e["raceName"] == "Woodland") == 2 and not any(e["raceName"] == "Sylvan" for e in disk),
              f"subraces follow the renamed race: {[(e['name'], e['raceName']) for e in disk]}")
        rows = repo.config()["disabledEntries"]
        check({"category": "race", "source": "FalTest", "name": "Woodland (High)"} in rows
              and not any(r.get("name") == "Sylvan (High)" for r in rows), f"hidden subrace stays hidden: {rows}")
        app.destroy()
    print(f"  subraces: {len(subs)} official subraces round-trip; parent race, name clashes, rename OK")


def test_classes():
    """Every official class and subclass round-trips through its form and back into separate, linked entries unchanged."""
    index = fc.OfficialIndex()
    nb = ttk.Notebook(ROOT)
    forms = {"class": fc.ClassForm(nb), "subclass": fc.SubclassForm(nb)}
    counts, bad_form, bad_split = {}, [], []
    for prop in ("class", "subclass"):
        fprop = fc.FEATURE_OF[prop]
        for e in index.pool(prop):
            if "_copy" in e:
                continue
            joined = fc.join_features(prop, e, index.pool)
            forms[prop].load(joined)
            if forms[prop].dump() != joined:
                bad_form.append(f"{prop} {e['name']} ({e.get('className', '')})")
            main, feats = fc.split_features(prop, joined)
            owned = [f for f in index.pool(fprop) if fc.owns_feature(prop, e, f)]
            same_feats = sorted(map(json.dumps, feats)) == sorted(map(json.dumps, owned))
            if main != e or not same_feats:
                bad_split.append(f"{prop} {e['name']} ({e.get('className', '')})")
            counts[prop] = counts.get(prop, 0) + 1
    check(not bad_form, f"class/subclass form round-trip: {len(bad_form)} e.g. {bad_form[:4]}")
    check(not bad_split, f"class/subclass split round-trip: {len(bad_split)} e.g. {bad_split[:4]}")
    nb.destroy()

    with TempRepo() as repo:
        app = fc.App()
        app.withdraw()
        app.update()
        pane = app.custom
        pane.new_entry("class")
        pane.editor.form.f_name.set_text("Warden")
        check(pane.save_entry(), "save class")
        book = repo.book()
        cls = book["class"][0]
        check(cls["classFeatures"] == ["First Feature|Warden|FalTest|1", {"classFeature": "Path|Warden|FalTest|3", "gainSubclassFeature": True}],
              f"class feature references: {cls['classFeatures']}")
        check([(f["name"], f["className"], f["level"]) for f in book["classFeature"]] == [("First Feature", "Warden", 1), ("Path", "Warden", 3)],
              "class features stored as linked entries")
        check("_features" not in cls and all("_gainSubclassFeature" not in f for f in book["classFeature"]), "no editor-only keys on disk")
        check("classFeature" not in pane.groups(), "features aren't listed on their own")

        pane.new_entry("subclass")
        ed = pane.editor
        check(ed.form.c_class.get_value() == ("Warden", "FalTest"), f"new subclass defaults to the book's class: {ed.form.c_class.get_value()}")
        check("level 3" in ed.form.l_levels.cget("text"), f"subclass levels hint: {ed.form.l_levels.cget('text')}")
        ed.form.f_name.set_text("Path of Thorns")
        ed.form.f_short.set_text("Thorns")
        ed.form.features.add()
        ed.form.features.f_name.set_text("Thorn Ward")
        ed.form.features.f_level.set_text("7")
        check(pane.save_entry(), "save subclass")
        book = repo.book()
        sub = book["subclass"][0]
        check(sub["shortName"] == "Thorns" and sub["subclassFeatures"] == ["New Subclass|Warden|FalTest|Thorns|FalTest|3",
                                                                          "Thorn Ward|Warden|FalTest|Thorns|FalTest|7"],
              f"subclass references: {sub}")
        check(len(book["subclassFeature"]) == 2 and all(f["subclassShortName"] == "Thorns" for f in book["subclassFeature"]),
              "subclass features stored, renamed with the short name")

        # Rename the class: the subclass, its features and references follow
        pane.open_entry("class", 0)
        pane.editor.form.f_name.set_text("Keeper")
        check(pane.save_entry(), "rename class")
        book = repo.book()
        check(book["subclass"][0]["className"] == "Keeper" and all(f["className"] == "Keeper" for f in book["subclassFeature"] + book["classFeature"])
              and book["subclass"][0]["subclassFeatures"][0] == "New Subclass|Keeper|FalTest|Thorns|FalTest|3",
              f"class rename cascades: {book['subclass'][0]}")

        # Duplicate and delete a subclass: features are copied / removed with it
        pane.tree.selection_set("e|subclass|0")
        pane.duplicate_entry()
        check(len(repo.book()["subclassFeature"]) == 4, "duplicate subclass copies its features")
        fc.messagebox.askyesno, orig_ask = (lambda *a, **k: True), fc.messagebox.askyesno
        try:
            pane.tree.selection_set("e|subclass|1")
            pane.delete_entry()
        finally:
            fc.messagebox.askyesno = orig_ask
        check(len(repo.book()["subclass"]) == 1 and len(repo.book()["subclassFeature"]) == 2, "delete subclass removes its features")

        # Save your own version of an official subclass: it and its features move into the book; the original is hidden
        off = app.official
        app.nb.select(1)
        off.ensure_loaded()
        off.open_source("PHB")
        idx = next(i for i, e in enumerate(off.groups()["subclass"]) if e["name"] == "Champion")
        off.open_entry("subclass", idx)
        check(len(off.editor.form.features.items) == 6, f"official subclass features shown: {len(off.editor.form.features.items)}")
        orig_ask_copy = fc.ask_copy_target
        fc.ask_copy_target = lambda *a, **k: (app.custom.books[0], True)
        try:
            check(off.save_copy(), "save own version of Champion")
        finally:
            fc.ask_copy_target = orig_ask_copy
        book = repo.book()
        champ = next(s for s in book["subclass"] if s["name"] == "Champion")
        feats = [f for f in book["subclassFeature"] if f["subclassShortName"] == "Champion"]
        check(champ["source"] == "FalTest" and champ["className"] == "Fighter" and len(feats) == 6
              and all(f["source"] == "FalTest" and f["subclassSource"] == "FalTest" and "page" not in f for f in feats),
              f"own version of Champion: {champ.get('subclassFeatures')}")
        check(any(r.get("name") == "Champion" and r.get("category") == "subclass" for r in repo.config()["disabledEntries"]), "original Champion hidden")
        app.destroy()
    print(f"  classes: {counts.get('class', 0)} classes, {counts.get('subclass', 0)} subclasses round-trip; create / rename / duplicate / copy OK")


def test_info_and_pictures():
    """The "Info & images" tab (fluff) and pictures in text."""
    text = "Intro.\n\n![A map](homebrew/images/map.png)\n\n## Section\n\n![](https://example.com/x.webp)"
    ents = fc.text_to_entries(text)
    check(ents == ["Intro.", {"type": "image", "href": {"type": "external", "url": "homebrew/images/map.png"}, "title": "A map"},
                   {"type": "entries", "name": "Section", "entries": [{"type": "image", "href": {"type": "external", "url": "https://example.com/x.webp"}}]}],
          f"pictures in text: {ents}")
    check(fc.entries_to_text(ents) == text, "pictures round-trip as text")
    check(fc.entries_to_text([{"type": "image", "href": {"type": "internal", "path": "x.webp"}}]) is None, "official pictures stay JSON-only")

    with tempfile.TemporaryDirectory() as tmp:
        pic = Path(tmp) / "My Map!.PNG"
        pic.write_bytes(b"png1")
        with TempRepo() as repo:
            check(fc.copy_picture(pic) == "homebrew/images/my-map.png" and (repo.path / "images" / "my-map.png").read_bytes() == b"png1", "copy picture")
            check(fc.copy_picture(pic) == "homebrew/images/my-map.png", "same picture isn't copied twice")
            pic.write_bytes(b"png2")
            check(fc.copy_picture(pic) == "homebrew/images/my-map-2.png", "different picture with the same name gets a new name")

            app = fc.App()
            app.withdraw()
            app.update()
            pane = app.custom
            pane.new_entry("monster")
            fl = pane.editor.form.fluff
            fl.e_info.text.insert("1.0", "Lives in caves.")
            fl._add("homebrew/images/my-map.png")
            fl.lb.selection_set(0)
            orig = fc.simpledialog.askstring
            fc.simpledialog.askstring = lambda *a, **k: "Cave map"
            try:
                fl._caption()
            finally:
                fc.simpledialog.askstring = orig
            check(pane.save_entry(), "save creature with info and picture")
            fluff = repo.book()["monster"][0]["fluff"]
            check(fluff == {"entries": ["Lives in caves."], "images": [{"type": "image", "href": {"type": "external", "url": "homebrew/images/my-map.png"},
                                                                        "title": "Cave map"}]}, f"fluff saved: {fluff}")
            fl.lb.selection_set(0)
            fl._remove()
            fl.e_info.text.delete("1.0", "end")
            check(pane.save_entry() and "fluff" not in repo.book()["monster"][0], "empty info removes fluff")
            app.destroy()

    index = fc.OfficialIndex()
    goblin = next(e for e in index.content["MM"]["monster"] if e["name"] == "Goblin")
    view = index.view_entity("monster", goblin)
    check(view.get("fluff", {}).get("entries") and view["fluff"].get("images"), "official info and pictures shown")
    print("  info & images: pictures in text, picture files, fluff tab, official fluff OK")


def test_manager_sources():
    """Source manager: sources whose names parser.js builds from templates or constants are listed too."""
    import faleria_manager as fm
    names = {s.id: s.name for s in fm.load_official_sources()}
    for sid, name in (("TftYP", "Tales from the Yawning Portal"), ("TftYP-WPM", "Tales from the Yawning Portal: White Plume Mountain"),
                      ("MisMV1", "Misplaced Monsters: Volume 1"), ("MCV2DC", "Monstrous Compendium Volume 2: Dragonlance Creatures"),
                      ("PSA", "Plane Shift: Amonkhet")):
        check(names.get(sid) == name, f"manager source {sid}: {names.get(sid)!r}")
    check(names.get("PHB") in ("Player's Handbook", "Player's Handbook (2014)"), f"manager source PHB: {names.get('PHB')!r}")
    print(f"  source manager: {len(names)} official sources, incl. template-built names")


def test_manager_colors():
    """Source Manager colors: site defaults, overrides for official books (config), custom books' own color (book file)."""
    import faleria_manager as fm
    check(fm.normalize_color("ABC") == "#aabbcc" and fm.normalize_color("#12ab9F") == "#12ab9f" and fm.normalize_color("red") is None, "normalize colors")
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        (tmp / "index.json").write_text(json.dumps({"toImport": ["FalTest.json"]}), encoding="utf-8")
        (tmp / "FalTest.json").write_text(json.dumps({"_meta": {"sources": [{"json": "FalTest", "full": "Test Book", "version": "1.0.0"}],
                                                                "dateAdded": 0, "dateLastModified": 0, "edition": "classic"}}), encoding="utf-8")
        (tmp / "config.json").write_text(json.dumps({"disabledSources": [], "faleriaSources": [], "disabledEntries": [{"category": "spell", "source": "XGE"}]}),
                                         encoding="utf-8")
        old = fm.BREW_DIR, fm.BREW_INDEX_PATH, fm.CONFIG_PATH
        fm.BREW_DIR, fm.BREW_INDEX_PATH, fm.CONFIG_PATH = tmp, tmp / "index.json", tmp / "config.json"
        try:
            repo = fm.Repo()
            check(repo.color("PHB") == "#4a6898" and repo.color("XPHB") == "#ed7c00" and repo.color("FalTest") is None, "default colors")
            repo.set_color("PHB", "#112233")
            repo.set_color("XPHB", "#ED7C00")  # same as the default: no override
            repo.set_color("FalTest", "#aa0000")
            repo.save_config()
            cfg = json.loads((tmp / "config.json").read_text(encoding="utf-8"))
            check(cfg.get("sourceColors") == {"PHB": "#112233"} and cfg["disabledEntries"] == [{"category": "spell", "source": "XGE"}],
                  f"official color override saved: {cfg.get('sourceColors')}")
            meta = json.loads((tmp / "FalTest.json").read_text(encoding="utf-8"))["_meta"]["sources"][0]
            check(meta.get("color") == "aa0000", f"custom book color saved in its file: {meta}")
            repo = fm.Repo()
            check(repo.color("PHB") == "#112233" and repo.color("FalTest") == "#aa0000", "colors reloaded")
            repo.set_color("PHB", None)
            repo.set_color("FalTest", None)
            repo.save_config()
            cfg = json.loads((tmp / "config.json").read_text(encoding="utf-8"))
            meta = json.loads((tmp / "FalTest.json").read_text(encoding="utf-8"))["_meta"]["sources"][0]
            check("sourceColors" not in cfg and "color" not in meta, "default colors restored")
            repo.create_book("FalNew", "New Book", "", [], "", "", False, color="#00ff00")
            check(fm.read_json(tmp / "FalNew.json")["_meta"]["sources"][0]["color"] == "00ff00" and repo.color("FalNew") == "#00ff00", "new book color")
            repo.set_color("FalTest", "#123456")  # unsaved pick on another book survives editing this one
            repo.update_book("FalNew", "New Book", "", [], "", "", "#0000ff")
            check(repo.color("FalNew") == "#0000ff" and repo.color("FalTest") == "#123456", "update book color keeps other unsaved picks")
        finally:
            fm.BREW_DIR, fm.BREW_INDEX_PATH, fm.CONFIG_PATH = old
    print("  source manager: colors (defaults, overrides, custom books) OK")


def test_manager_disable_all():
    """Source manager: "Disable all official" / "Enable all" (in memory only; the config file is not saved)."""
    import faleria_manager as fm
    app = fm.App()
    app.withdraw()
    orig_ask = fm.messagebox.askyesno
    fm.messagebox.askyesno = lambda *a, **k: True
    try:
        before = set(app.repo.disabled)
        app.tab_sources.disable_all()
        check(app.repo.disabled >= {s.id for s in app.repo.official}, "disable all: every official source disabled")
        check(not ({s.id for s in app.repo.custom} - before) & app.repo.disabled, "disable all: custom books untouched")
        check(app.is_dirty, "disable all: marks unsaved changes")
        app.tab_sources.enable_all()
        check(not app.repo.disabled, "enable all")
    finally:
        fm.messagebox.askyesno = orig_ask
        app.destroy()
    print("  source manager: disable all / enable all OK")


if __name__ == "__main__":
    ROOT = tk.Tk()
    ROOT.withdraw()

    spells = load_all("spells/spells-*.json", "spell")
    items = load_all("items.json", "item") + load_all("items-base.json", "baseitem")
    monsters = load_all("bestiary/bestiary-*.json", "monster")

    print("Running FaleriaTools applet tests")
    test_entries_codec(spells + items + monsters)
    test_round_trip(ROOT, fc.SpellForm, spells, "spells")
    test_round_trip(ROOT, fc.ItemForm, items, "items")
    test_round_trip(ROOT, fc.MonsterForm, monsters, "creatures")
    test_form_edits(ROOT)
    test_book_and_import()
    test_app_smoke()
    test_hidden_content()
    test_official_pane()
    test_subraces()
    test_classes()
    test_info_and_pictures()
    test_tokens_and_item_properties()
    test_copies()
    test_bonus_versions()
    test_nonmagical_resist()
    test_mundane_items_listed()
    test_manager_sources()
    test_manager_colors()
    test_manager_disable_all()

    if FAILURES:
        print(f"\n{len(FAILURES)} FAILURE(S):")
        for f in FAILURES[:40]:
            print("  -", f)
        sys.exit(1)
    print("\nAll tests passed.")
