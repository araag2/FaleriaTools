import {books, site} from "./site.mjs";
import {make, sheetOf, worn} from "./help.mjs";
import assert from "node:assert/strict";
import {copyItem} from "../model/equipment.js";
import {test} from "node:test";

const {factsOf} = await import("../texts.js");

/** What a custom book adds: weapons, tools, armor and senses of its own, and what a race lets players pick. */

const grantsOf = (sheet, ...kinds) => sheet.grants.filter(it => kinds.includes(it.kind)).map(it => `${it.kind} ${it.name}`);
const optionsOf = (sheet, id) => sheet.choices.find(it => it.id === id).options().map(it => it.label);

test("the weapons and tools of a custom book can be picked as proficiencies, but not the magic ones", () => {
	const kinds = books.weaponKinds().map(it => it.name);
	assert.ok(kinds.includes("Zweihook") && kinds.includes("Zither bow") && !kinds.includes("+1 Zweihook"));
	assert.deepEqual(books.ownTools().filter(it => it.source === "TEST").map(it => it.name), ["Zinc sickle"]);
	assert.ok(books.ownSenses().includes("stonevision"));
});

test("a race with picks of any kind, a sense and a category of tools", () => {
	const picks = {"race/picks": ["other/Stone sense"], "race/toolProficiencies/anyHarvestingTool": ["tool/zinc sickle"]};
	const sheet = sheetOf(make({race: "Zwerg|TEST", picks}));
	assert.deepEqual(optionsOf(sheet, "race/picks"), ["Smith's tools", "Dwarvish", "History", "Zweihook", "Woven armor", "Stone sense"]);
	assert.equal(sheet.choices.find(it => it.id === "race/picks").label, "Your choice");
	assert.deepEqual(optionsOf(sheet, "race/toolProficiencies/anyHarvestingTool"), ["Herbalism kit", "Zinc sickle"]);
	assert.deepEqual(grantsOf(sheet, "stonevision", "other", "tool"), ["tool zinc sickle", "stonevision 60", "other stone sense"]);
	const armed = sheetOf(make({race: "Zwerg|TEST", picks: {"race/picks": ["weapon/zweihook"]}, items: [worn("Zweihook|TEST"), worn("+1 Zweihook|TEST")]}));
	assert.deepEqual(armed.attacks.slice(0, 2).map(it => it.isProficient), [true, true], "also with a magic one of that kind");
});

test("a subrace: its own picks and spells next to those of its race", () => {
	const ref = `${books.list("race").find(it => it._baseName === "Zwerg").name}|TEST`;
	const picks = {"race/picks": ["skill/history"], "race/sub/picks": ["skill/arcana", "skill/stealth"], "race/spells/ability": ["wis"]};
	const at = level => sheetOf(make({race: ref, levels: {"Fighter|PHB": level}, picks}));
	assert.deepEqual(grantsOf(at(1), "skill").sort(), ["skill arcana", "skill history", "skill stealth"]);
	const spellsAt = level => at(level).spellcasting.sources.flatMap(it => it.spells ?? []).map(({ent, use}) => `${ent.name}${use ? ` ${use.max}/${use.per}` : ""}`);
	assert.deepEqual(spellsAt(1), ["Light"]);
	assert.deepEqual(spellsAt(3).sort(), ["Darkness 1/long", "Light", "Misty Step 1/long"]);
	assert.ok(spellsAt(5).includes("Shield 3/short"));
});

test("a weapon with two types of damage, armor with a category, and ammunition", () => {
	const [attack] = sheetOf(make({items: [worn("Zweihook|TEST")]})).attacks;
	assert.deepEqual([attack.damageType, attack.otherTypes], ["slashing", ["bludgeoning"]]);
	assert.equal(copyItem(books.get("item", "Zealot's Robes|TEST")).armorCategory, "woven");
	const facts = ref => Object.fromEntries(factsOf("item", copyItem(books.get("item", ref))));
	assert.match(facts("Zweihook|TEST").Damage, /^1d8 slashing or bludgeoning$/i);
	assert.equal(facts("Zither bow|TEST").Ammunition, "Pellet");
	const [typed] = [books.get("item", "Zealot's Robes|TEST")].map(it => site.Renderer.item.getTypeRarityAndAttunementHtmlParts(it));
	assert.match(JSON.stringify(typed), /woven armor/i);
});
