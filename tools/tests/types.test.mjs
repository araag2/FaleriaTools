import assert from "node:assert/strict";
import {test} from "node:test";
import {CUSTOM, Form, FormError} from "../editor/fields.js";
import {getType} from "../editor/types/index.js";

/** What each type's form writes. Creatures are in forms.test.mjs. */

const book = {id: "Test"};
const own = [
	{type: getType("class"), book, source: "Test", ent: {name: "Sage", source: "Test", classFeatures: [{classFeature: "Path|Sage|Test|2", gainSubclassFeature: true}]}},
	{type: getType("race"), book, source: "Test", ent: {name: "Skyfolk", source: "Test"}},
];
const database = {getOwnRows: () => own};
const pCreate = async (prop, extra) => ({...await getType(prop).pCreate(book, database), ...extra});

/** An entry after changing some values in its form. Groups can be given in part. */
function edit (prop, ent, values) {
	const form = new Form(getType(prop).fields, ent);
	for (const [id, val] of Object.entries(values)) {
		assert.ok(id in form.values, `there is no field "${id}"`);
		form.values[id] = typeof val === "object" && val && !Array.isArray(val) ? {...form.values[id], ...val} : val;
	}
	return form.dump();
}
/** Each of [{changed values}, {the keys that should come out}]; `undefined` is a key that shouldn't be there. */
function check (prop, ent, cases) {
	for (const [values, wanted] of cases) {
		const out = edit(prop, ent, values);
		for (const [k, v] of Object.entries(wanted)) assert.deepEqual(out[k], v, `${prop} ${k} after ${JSON.stringify(values)}`);
		for (const k of Object.keys(ent)) if (!(k in wanted)) assert.deepEqual(out[k], ent[k], `${prop} ${k} should stay as it was after ${JSON.stringify(values)}`);
	}
}
function checkMistakes (prop, ent, mistakes) {
	for (const [values, message] of mistakes) assert.throws(() => edit(prop, ent, values), err => err instanceof FormError && message.test(err.message), JSON.stringify(values));
}

test("spell", async () => {
	const ent = await pCreate("spell");
	check("spell", ent, [
		[{level: 0, school: "necromancy"}, {level: 0, school: "N"}],
		[{time: {unit: "reaction", condition: "which you take when hit"}}, {time: [{number: 1, unit: "reaction", condition: "which you take when hit"}]}],
		[{range: {kind: "touch"}}, {range: {type: "point", distance: {type: "touch"}}}],
		[{range: {kind: "cone", amount: "15"}}, {range: {type: "cone", distance: {type: "feet", amount: 15}}}],
		[{range: {kind: "special"}}, {range: {type: "special"}}],
		[{duration: {kind: "hour", amount: "8", concentration: true}}, {duration: [{type: "timed", duration: {type: "hour", amount: 8}, concentration: true}]}],
		[{duration: {kind: "triggered"}}, {duration: [{type: "permanent", ends: ["dispel", "trigger"]}]}],
		[{components: {m: true, text: "a bat"}}, {components: {v: true, s: true, m: "a bat"}}],
		[{components: {s: false, m: true, text: "a pearl", cost: "100", consume: true}}, {components: {v: true, m: {text: "a pearl", cost: 10000, consume: true}}}],
		[{ritual: true}, {meta: {ritual: true}}],
		[{classes: [{name: "Bard", source: "PHB"}]}, {classes: {fromClassList: [{name: "Bard", source: "PHB"}]}}],
		[{entriesHigherLevel: "More."}, {entriesHigherLevel: [{type: "entries", name: "At Higher Levels", entries: ["More."]}]}],
		[{damageInflict: ["fire"], savingThrow: ["wisdom"]}, {damageInflict: ["fire"], savingThrow: ["wisdom"]}],
	]);
	checkMistakes("spell", ent, [
		[{time: {number: ""}}, /"Casting time" is required/],
		[{range: {amount: "far"}}, /"Range" must be a whole number/],
		[{school: "Fire"}, /pick one from the list/],
		[{components: {m: true, cost: "5"}}, /needs a description/],
		[{classes: ["Jester"]}, /there is no "Jester"/],
	]);
	// The subclasses that have it stay, whatever happens to its classes
	const official = {...ent, classes: {fromClassList: [{name: "Bard", source: "PHB"}], fromSubclass: [{class: {}, subclass: {}}]}, meta: {ritual: true, technomagic: true}};
	check("spell", official, [
		[{classes: []}, {classes: {fromSubclass: official.classes.fromSubclass}}],
		[{ritual: false}, {meta: {technomagic: true}}],
	]);
});

test("item", async () => {
	const ent = await pCreate("item");
	check("item", ent, [
		[{kind: "M", weaponCategory: "martial", dmg1: "1d8", dmgType: "slashing", property: ["V", "SV|Test"]}, {type: "M", wondrous: undefined, weaponCategory: "martial", dmg1: "1d8", dmgType: "S", property: ["V", "SV|Test"]}],
		[{kind: "RG|DMG"}, {type: "RG|DMG", wondrous: undefined}],
		[{kind: ""}, {type: undefined, wondrous: undefined}],
		[{kind: "HA", ac: "18", strength: "15", stealth: true}, {type: "HA", wondrous: undefined, ac: 18, strength: "15", stealth: true}],
		[{rarity: "Very rare", value: "1500.5", weight: "0.5"}, {rarity: "very rare", value: 150050, weight: 0.5}],
		[{reqAttune: {how: "yes"}}, {reqAttune: true}],
		[{reqAttune: {how: "by", who: "by a wizard"}}, {reqAttune: "by a wizard"}],
		[{charges: "7", recharge: "Dawn", rechargeAmount: "{@dice 1d6 + 1}"}, {charges: 7, recharge: "dawn", rechargeAmount: "{@dice 1d6 + 1}"}],
		[{bonusSpellAttack: "+1", resist: ["fire"], curse: true}, {bonusSpellAttack: "+1", resist: ["fire"], curse: true}],
	]);
	checkMistakes("item", ent, [
		[{reqAttune: {how: "by"}}, /say who can attune/],
		[{value: "x"}, /"Value" must be a number/],
		[{charges: "1.5"}, /"Charges" must be a whole number/],
		[{property: ["V", "Shiny"]}, /there is no "Shiny"/],
	]);
	// A type stored the short way, as in the older books, isn't rewritten
	assert.equal(edit("item", {...ent, type: "RG", wondrous: undefined}, {weight: "1"}).type, "RG");
});

test("armor: Dexterity is only added to new light armor if the writer wants it to, and nothing changes for what is there", async () => {
	const ent = await pCreate("item");
	const armor = {...ent, wondrous: undefined, type: "LA", ac: 11};
	delete armor.wondrous;
	const read = own => new Form(getType("item").fields, own).values.dexterityMax;
	assert.deepEqual([read(armor), read({...armor, type: "MA|XPHB"}), read({...armor, type: "HA"}), read({...armor, dexterityMax: 0}), read({...armor, type: "MA", dexterityMax: null}), read({...armor, dexterityMax: 9})], [null, 2, 0, 0, null, CUSTOM]);

	const made = values => { const {type, ac, dexterityMax} = edit("item", ent, {ac: "11", ...values}); return [type, ac, dexterityMax]; };
	assert.deepEqual(made({kind: "LA"}), ["LA", 11, 0], "new light armor");
	assert.deepEqual(made({kind: "LA", dexterityMax: null}), ["LA", 11, undefined]);
	assert.deepEqual(made({kind: "LA", dexterityMax: 1}), ["LA", 11, 1]);
	assert.deepEqual(made({kind: "MA", dexterityMax: 2}), ["MA", 11, undefined]);
	assert.deepEqual(made({kind: "HA"}), ["HA", 11, undefined]);
	assert.deepEqual(edit("item", armor, {ac: "12"}), {...armor, ac: 12}, "light armor that is there keeps its Dexterity");
	assert.deepEqual(edit("item", armor, {dexterityMax: 0}), {...armor, dexterityMax: 0});
	assert.deepEqual(edit("item", {...armor, dexterityMax: 0}, {kind: "RG|DMG"}), {...armor, type: "RG|DMG"}, "nothing is left of it on a ring");

	const {follows} = getType("item").fields.find(it => it.id === "dexterityMax");
	assert.deepEqual([follows.id, ...["LA", "MA|XPHB", "HA", "wondrous", CUSTOM].map(kind => follows.get({kind}))], ["kind", 0, 2, 0, 0, 0]);
});

test("item property: its name is also the heading of its text", async () => {
	const ent = await pCreate("itemProperty");
	check("itemProperty", ent, [
		[{name: "Silvered", abbreviation: "SV"}, {name: "Silvered", abbreviation: "SV", entries: [{type: "entries", name: "Silvered", entries: ["Describe what the property does."]}]}],
		[{entries: "Shines."}, {entries: [{type: "entries", name: "New property", entries: ["Shines."]}]}],
		[{name: "Silvered", entries: "Shines."}, {name: "Silvered", entries: [{type: "entries", name: "Silvered", entries: ["Shines."]}]}],
	]);
	checkMistakes("itemProperty", ent, [[{abbreviation: ""}, /abbreviation is required/], [{abbreviation: "a|b"}, /can't contain/], [{name: " "}, /name can't be empty/]]);
});

test("class", async () => {
	const ent = await pCreate("class");
	const {startingProficiencies: given} = ent;
	check("class", ent, [
		[{hd: {number: 1, faces: 12}, subclassTitle: "Oath", proficiency: ["dex", "int"]}, {hd: {number: 1, faces: 12}, subclassTitle: "Oath", proficiency: ["dex", "int"]}],
		[{armor: [], tools: ["thieves' tools"]}, {startingProficiencies: {weapons: given.weapons, skills: given.skills, tools: ["thieves' tools"]}}],
		[{skills: {count: "3", from: []}}, {startingProficiencies: {...given, skills: [{any: 3}]}}],
		[{skills: {count: "1", from: ["Arcana", "history"]}}, {startingProficiencies: {...given, skills: [{choose: {from: ["arcana", "history"], count: 1}}]}}],
		[{classSpells: [{className: "Wizard", classSource: "PHB"}, "blot|test"]}, {classSpells: [{className: "Wizard", classSource: "PHB"}, "blot|test"]}],
	]);
	checkMistakes("class", ent, [
		[{skills: {count: ""}}, /"Skills to choose" is required/],
		[{classSpells: ["Blot"]}, /there is no "Blot".*Pick spells/],
		[{_features: [{name: "", level: 1}]}, /needs a name/],
		[{_features: [{name: "Rage", level: 21}]}, /"Rage": the level must be a whole number from 1 to 20/],
	]);
	// The search filters of an official class have their own list, which would be out of date
	const official = {...ent, startingProficiencies: {...given, armorProficiencies: [{light: true}]}};
	assert.deepEqual(edit("class", official, {armor: ["heavy"]}).startingProficiencies, {...given, armor: ["heavy"]});
});

test("class: spell slots in the class table", async () => {
	const ent = await pCreate("class", {classTableGroups: [{colLabels: ["Rages"], rows: [[1]]}]});
	const caster = edit("class", ent, {casting: {progression: "1/3", ability: "wis", slots: true}});
	assert.deepEqual([caster.casterProgression, caster.spellcastingAbility], ["1/3", "wis"]);
	const [rages, slots] = caster.classTableGroups;
	assert.deepEqual(rages, ent.classTableGroups[0]);
	assert.deepEqual(slots.colLabels, ["1st", "2nd", "3rd", "4th"]);
	assert.deepEqual([1, 2, 3, 7, 19, 20].map(level => slots.rowsSpellProgression[level - 1]), [[0, 0, 0, 0], [0, 0, 0, 0], [2, 0, 0, 0], [4, 2, 0, 0], [4, 3, 3, 1], [4, 3, 3, 1]]);
	const slotsAt = (progression, level) => edit("class", ent, {casting: {progression, slots: true}}).classTableGroups[1].rowsSpellProgression[level - 1].filter(Boolean);
	assert.deepEqual([slotsAt("full", 20), slotsAt("1/2", 1), slotsAt("1/2", 20), slotsAt("artificer", 1)], [[4, 3, 3, 3, 3, 2, 2, 1, 1], [], [4, 3, 3, 3, 2], [2]]);
	assert.deepEqual(edit("class", caster, {casting: {progression: "pact"}}).classTableGroups[1].rows.filter((_, i) => [0, 10, 16].includes(i)), [[1, "1st"], [3, "5th"], [4, "5th"]]);
	assert.deepEqual(edit("class", caster, {casting: {slots: false}}).classTableGroups, ent.classTableGroups);
	assert.deepEqual(edit("class", caster, {casting: {progression: null}}).classTableGroups, ent.classTableGroups);
});

test("subclass: starts in the book's own class, and its short name follows its name", async () => {
	const ent = await pCreate("subclass");
	assert.deepEqual([ent.className, ent.classSource, ent._features[0].level], ["Sage", "Test", 2]);
	check("subclass", {...ent, shortName: ent.name}, [
		[{name: "Path of Ink"}, {name: "Path of Ink", shortName: "Path of Ink"}],
		[{name: "Path of Ink", shortName: "Ink"}, {name: "Path of Ink", shortName: "Ink"}],
		[{class: {name: "Wizard", source: "PHB"}}, {className: "Wizard", classSource: "PHB"}],
	]);
	check("subclass", {...ent, shortName: "Ink"}, [[{name: "Path of Ash"}, {name: "Path of Ash", shortName: "Ink"}], [{shortName: ""}, {shortName: ent.name}]]);
	checkMistakes("subclass", ent, [[{class: {name: "", source: ""}}, /Pick the class/]]);
});

test("race and subrace", async () => {
	const ent = await pCreate("race");
	check("race", ent, [
		[{size: ["S", "M"], creatureTypes: ["fey"], darkvision: "60 ft.", blindsight: "15"}, {size: ["S", "M"], creatureTypes: ["fey"], darkvision: 60, blindsight: 15}],
		[{speed: {walk: "35"}}, {speed: 35}],
		[{speed: {fly: "as walking", swim: "20"}}, {speed: {walk: 30, fly: true, swim: 20}}],
		[{ability: {how: "fixed", dex: "2", wis: "1"}}, {ability: [{dex: 2, wis: 1}]}],
		[{ability: {how: "choose", cha: "2", count: "2", from: ["str", "dex"]}}, {ability: [{cha: 2, choose: {from: ["str", "dex"], count: 2}}]}],
		[{ability: {how: "pair"}}, {ability: [{choose: {weighted: {from: ["str", "dex", "con", "int", "wis", "cha"], weights: [2, 1]}}}]}],
		[{age: {mature: "18", max: "80"}}, {age: {mature: 18, max: 80}}],
		[{languageProficiencies: ["common", {anyStandard: 1}]}, {languageProficiencies: [{common: true, anyStandard: 1}]}],
		[{skillProficiencies: {fixed: ["perception"], count: "1", from: ["Arcana"]}}, {skillProficiencies: [{perception: true, choose: {from: ["arcana"], count: 1}}]}],
		// A heading in the description becomes a trait, next to the others
		[{intro: "Tall.\n\n## Wings\n\nThey fly.", traits: [{type: "entries", name: "Keen", entries: ["Sees far."]}]}, {entries: ["Tall.", {type: "entries", name: "Wings", entries: ["They fly."]}, {type: "entries", name: "Keen", entries: ["Sees far."]}]}],
		[{intro: ""}, {entries: undefined}],
	]);
	checkMistakes("race", ent, [
		[{speed: {walk: "fast"}}, /Walk speed" must be a whole number/],
		[{ability: {how: "fixed"}}, /fill in at least one bonus/],
		[{ability: {how: "pair", from: []}}, /tick at least one/],
		[{darkvision: "far"}, /"Darkvision" must be a whole number/],
	]);
	const subrace = await pCreate("subrace");
	assert.deepEqual([subrace.raceName, subrace.raceSource], ["Skyfolk", "Test"]);
	check("subrace", subrace, [[{race: {name: "Elf", source: "PHB"}}, {raceName: "Elf", raceSource: "PHB"}]]);
});

test("the simple types", async () => {
	check("feat", await pCreate("feat"), [
		[{category: "O", prerequisite: {level: "4", other: "Strength 13 or higher"}, repeatable: true}, {category: "O", prerequisite: [{level: 4, other: "Strength 13 or higher"}], repeatable: true}],
	]);
	const background = await pCreate("background");
	check("background", background, [
		[{intro: "- **Tools:** One\n- **Money:** 10 gp"}, {entries: [{type: "list", style: "list-hang-notitle", items: [{type: "item", name: "Tools:", entry: "One"}, {type: "item", name: "Money:", entry: "10 gp"}]}, background.entries[1]]}],
		[{traits: []}, {entries: [background.entries[0]]}],
	]);
	check("optionalfeature", await pCreate("optionalfeature"), [[{featureType: ["EI", "Rune"]}, {featureType: ["EI", "Rune"]}]]);
	check("deity", await pCreate("deity"), [[{pantheon: "Skies", alignment: "chaotic good", domains: ["Life"], altNames: ["Old One"]}, {pantheon: "Skies", alignment: ["C", "G"], domains: ["Life"], altNames: ["Old One"]}]]);
	check("object", await pCreate("object"), [[{ac: "as its owner", hp: "30"}, {ac: {special: "as its owner"}, hp: 30}]]);
	check("action", await pCreate("action"), [[{time: "Bonus action"}, {time: [{number: 1, unit: "bonus"}]}], [{time: "Part of a rest"}, {time: ["Part of a rest"]}]]);
	check("trap", await pCreate("trap"), [[{trapHazType: "MAG"}, {trapHazType: "MAG"}]]);
});

test("lore and pictures are the same for every type", async () => {
	const ent = await pCreate("condition");
	const picture = {type: "image", href: {type: "external", url: "homebrew/images/a.png"}};
	check("condition", ent, [
		[{lore: "One.\n\nTwo."}, {fluff: {entries: ["One.", "Two."]}}],
		[{pictures: [picture]}, {fluff: {images: [picture]}}],
		[{lore: "One.", pictures: [picture]}, {fluff: {entries: ["One."], images: [picture]}}],
	]);
	check("condition", {...ent, fluff: {entries: ["One."], images: [picture]}}, [[{lore: ""}, {fluff: {images: [picture]}}], [{lore: "", pictures: []}, {fluff: undefined}]]);
	assert.equal(new Form(getType("condition").fields, {...ent, fluff: {_copy: {}}}).values.lore, CUSTOM);
});

test("aspiration: its data for the character app, and the text written from that", async () => {
	const type = getType("charoption");
	const ent = await pCreate("charoption");
	const out = edit("charoption", ent, {
		about: "A youth who leaves home.",
		basics: {faces: 6, prof: ""},
		savingThrowProficiencies: ["str", "dex"],
		startingEquipment: {gold: "5", items: ["common clothes|PHB", "2 rations (1 day)|PHB", "3 x torch|PHB", "10-foot pole", "trinket"]},
		features: [{name: "Young Blood", entries: ["Stronger."]}],
		keeps: [{name: "From Whence You Came", entries: ["Choose a feat."]}],
		feats: ["Alert|PHB", "Lucky|PHB"],
		bonuses: [{to: "hp", value: "+1", when: ""}],
		unarmed: {die: 4, isDex: true},
	});
	const {aspiration, bonuses, unarmed} = out.foundryFlags.faleria;
	assert.deepEqual({bonuses, unarmed}, {bonuses: [{to: "hp", value: 1}], unarmed: {die: 4, abilities: ["dex"]}});
	assert.deepEqual(aspiration, {
		about: ["A youth who leaves home."],
		hd: {number: 1, faces: 6},
		savingThrowProficiencies: [{choose: {from: ["str", "dex"]}}],
		skillProficiencies: [{choose: {from: ["athletics", "acrobatics"], count: 1}}],
		startingEquipment: [{_: [{item: "common clothes|PHB"}, {item: "rations (1 day)|PHB", quantity: 2}, {item: "torch|PHB", quantity: 3}, {special: "10-foot pole"}, {special: "trinket"}, {value: 500}]}],
		features: [{name: "Young Blood", entries: ["Stronger."]}],
		keeps: [{name: "From Whence You Came", entries: ["Choose a feat."]}],
		feats: ["Alert|PHB", "Lucky|PHB"],
	});
	const [about, facts, before, after] = out.entries;
	assert.equal(about, "A youth who leaves home.");
	assert.deepEqual(facts.items.map(it => it.entry), [
		"1d6", "6 + your Constitution modifier", "+1", "Strength or Dexterity", "{@skill Athletics} or {@skill Acrobatics}",
		"{@item common clothes|PHB}, 2 × {@item rations (1 day)|PHB}, 3 × {@item torch|PHB}, 10-foot pole, trinket, 5 gp, in addition to that of your background",
	]);
	assert.deepEqual([before.name, before.entries[1].name, after.name, after.entries.map(it => it.name)], ["At Level 0", "Young Blood", "From Level 1 On", ["From Whence You Came", "Feat"]]);
	assert.match(after.entries[1].entries[0], /one of these feats: \{@feat Alert\|PHB\} or \{@feat Lucky\|PHB\}\./);

	const form = new Form(type.fields, out);
	assert.deepEqual(form.dump({isWriteAll: true}), out);
	assert.ok(!Object.values(form.values).includes(CUSTOM), "the form shows all of it");
	checkMistakes("charoption", ent, [[{startingEquipment: {gold: "some"}}, /"Gold pieces" must be a number/]]);
	const gift = edit("charoption", {name: "Gift", source: "Test", optionType: ["DG"], entries: ["Old."]}, {plain: "New."});
	assert.deepEqual(gift, {name: "Gift", source: "Test", optionType: ["DG"], entries: ["New."]}, "the other kinds only have a text");
});

test("aspiration: proficiencies with armor, weapons and tools, and the classes it levels up to", async () => {
	const ent = await pCreate("charoption");
	const facts = it => Object.fromEntries(it.entries.find(entry => entry.type === "list").items.map(({name, entry}) => [name, entry]));
	assert.ok(!("Armor:" in facts(ent)) && !ent.entries.some(it => it.name === "Levels Up To"), "only what there is");
	const out = edit("charoption", ent, {
		armorProficiencies: ["light", "shield"],
		weaponProficiencies: ["simple", "longsword|phb"],
		toolProficiencies: ["smith's tools", {anyGamingSet: 1}, {any: 2}],
		levelsUpTo: ["Fighter|FBG", "Ranger|FBG"],
		feats: ["Alert|PHB"],
	});
	const {aspiration} = out.foundryFlags.faleria;
	assert.deepEqual([aspiration.armorProficiencies, aspiration.weaponProficiencies, aspiration.levelsUpTo], [[{light: true, shield: true}], [{"simple": true, "longsword|phb": true}], ["Fighter|FBG", "Ranger|FBG"]]);
	const {"Armor:": armor, "Weapons:": weapons, "Tools:": tools} = facts(out);
	assert.deepEqual([armor, weapons, tools], ["Light armor, Shields", "Simple weapons, {@item longsword|phb}", "Smith's tools, 1 gaming set of your choice, 2 tools of your choice"]);
	const levelsUpTo = () => out.entries.find(it => it.name === "Levels Up To").entries[0];
	assert.equal(levelsUpTo(), "Upon reaching level 1, you take one of these classes: {@class Fighter|FBG} or {@class Ranger|FBG}.");
	assert.deepEqual(new Form(getType("charoption").fields, out).dump({isWriteAll: true}), out);

	// A class or feat that gets another name
	const pointers = getType("charoption").pointers(out);
	assert.deepEqual(pointers.map(({prop, name, source}) => [prop, name, source]), [["class", "Fighter", "FBG"], ["class", "Ranger", "FBG"], ["feat", "Alert", "PHB"], ["item", "longsword", "phb"], ["baseitem", "longsword", "phb"]]);
	pointers[1].move("Warden", "LoV");
	assert.deepEqual(aspiration.levelsUpTo, ["Fighter|FBG", "Warden|LoV"]);
	assert.match(levelsUpTo(), /\{@class Warden\|LoV\}/);
	assert.match(edit("charoption", ent, {levelsUpTo: ["Fighter|FBG"]}).entries.find(it => it.name === "Levels Up To").entries[0], /you take the class \{@class Fighter\|FBG\}\.$/);
});

test("what an entry does in the character app", async () => {
	const ent = await pCreate("feat");
	const rules = values => edit("feat", ent, values).foundryFlags?.faleria;
	assert.deepEqual(rules({bonuses: [{to: "ac", value: "1", when: "armor"}, {to: "ac.base", value: "13 + DEX", when: "no armor"}]}), {bonuses: [{to: "ac", value: 1, when: "armor"}, {to: "ac.base", value: "13 + dex", when: "no armor"}]});
	assert.deepEqual(rules({uses: {max: "prof", per: "long"}}), {uses: {max: "prof", per: "long"}});
	assert.equal(edit("feat", {...ent, foundryFlags: {faleria: {uses: {max: 1, per: "long"}}}}, {uses: {max: ""}}).foundryFlags, undefined, "nothing empty stays behind");
	assert.deepEqual(edit("feat", {...ent, foundryFlags: {other: 1}}, {uses: {max: "2"}}).foundryFlags, {other: 1, faleria: {uses: {max: 2, per: "short"}}});
	for (const prop of ["race", "item", "optionalfeature", "feat"]) assert.ok(getType(prop).fields.some(it => it.id === "bonuses"), prop);
	checkMistakes("feat", ent, [
		[{bonuses: [{to: "ac", value: "a lot", when: ""}]}, /isn't a number or a formula/],
		[{bonuses: [{to: "ac", value: "", when: ""}]}, /isn't a number or a formula/],
	]);
});
