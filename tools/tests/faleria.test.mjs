import assert from "node:assert/strict";
import {test} from "node:test";
import {getType} from "../editor/types/index.js";
import {SCHOOLS} from "../../characters/model/choices.js";
import {readJson, site} from "./site.mjs";
import {isTool, toolCategoryOf} from "../../characters/model/item-kinds.js";
import {colored} from "../shared/symbols.js";

/** What `js/faleria.js` and the hooks of `node/faleria-patch.js` add to the site. */

const {Parser, Renderer, UrlUtil} = site;
site.VetoolsConfig ??= {get: () => "classic"};
site.UiUtil ??= {intToBonus: num => num < 0 ? `${num}` : `+${num}`};
await import("../../js/faleria.js");
const {FaleriaUtil} = site;

test("schools of magic: the same ones on the site, in the editor and in the character app", () => {
	const options = getType("spell").fields.find(it => it.id === "school").options;
	assert.equal(Parser.spSchoolAbvToFull("S"), "Soulamancy");
	assert.equal(Parser.spSchoolAbvToShort("S"), "Soul.");
	assert.deepEqual(Object.fromEntries(options), SCHOOLS);
	for (const [id, name] of options) assert.equal(Parser.spSchoolAbvToFull(id), name);
	assert.deepEqual(Parser.SKL_ABVS.filter(it => it !== "P").sort(), options.map(([id]) => id).sort());
	for (const [, name] of options) {
		const styles = [];
		colored({classList: {add: () => {}}, style: {setProperty: key => styles.push(key)}}, "school", name);
		assert.deepEqual(styles, ["--hue", "--strength"], `a color for ${name}`);
	}
});

test("armor: \"+ Dex\" is left out where Dexterity adds nothing", () => {
	const line = item => Renderer.item.getRenderedDamageAndProperties({ac: 11, ...item})[0];
	assert.equal(line({type: "LA"}), "AC 11 + Dex");
	assert.equal(line({type: "LA", dexterityMax: 0}), "AC 11");
	assert.equal(line({type: "LA", dexterityMax: 1}), "AC 11 + Dex (max 1)");
	assert.equal(line({type: "MA"}), "AC 11 + Dex (max 2)");
	assert.equal(line({type: "MA", dexterityMax: 0}), "AC 11");
	assert.equal(line({type: "MA", dexterityMax: null}), "AC 11 + Dex");
	assert.equal(line({type: "HA"}), "AC 11");
});

test("a condition of a custom book links to that book, where it is only named", () => {
	const before = site.BrewUtil2;
	site.BrewUtil2 = {getBrewProcessedFromCache: prop => prop === "condition" ? [{name: "Dazed", source: "FBG"}, {name: "Prone", source: "FBG"}] : []};
	try {
		assert.equal(Parser.getFullCondImm(["dazed", "prone", "disease"], {isEntry: true}), "{@condition dazed|FBG}, {@condition prone}, {@condition disease}");
		assert.equal(Parser.getFullCondImm(["dazed"], {isPlainText: true}), "dazed");
	} finally {
		site.BrewUtil2 = before;
	}
});

test("aspirations have a page and a search category of their own", () => {
	const aspiration = {name: "Brawler", source: "FBG", optionType: ["Aspiration"]};
	assert.ok(FaleriaUtil.isAspiration(aspiration) && !FaleriaUtil.isAspiration({optionType: ["DG"]}) && !FaleriaUtil.isAspiration({}));
	assert.equal(UrlUtil.URL_TO_HASH_BUILDER["aspirations.html"](aspiration), "brawler_fbg");
	class IndexableFile { constructor (opts) { Object.assign(this, opts); } }
	const [{category, baseUrl, include}] = FaleriaUtil.getIndexables(IndexableFile);
	assert.deepEqual([Parser.CAT_ID_TO_FULL[category], UrlUtil.CAT_TO_PAGE[category], baseUrl, include(aspiration)], ["Aspiration", "aspirations.html", "aspirations.html", true]);
});

const inRules = rules => ({foundryFlags: {faleria: rules}});

test("weapons: several types of damage, and ammunition", () => {
	const lines = item => Renderer.item.getRenderedDamageAndProperties(item);
	const before = site.BrewUtil2;
	site.BrewUtil2 = {hasSourceJson: source => source === "FBG"};
	try {
		const weapon = {source: "FBG", type: "M", dmg1: "1d8", dmgType: "S"};
		assert.match(lines(weapon)[0], /slashing$/i);
		assert.match(lines({...weapon, ...inRules({damageTypes: ["B", "P"]})})[0], /slashing or bludgeoning or piercing$/i);
		assert.deepEqual(FaleriaUtil.getDamageTypes({...weapon, ...inRules({damageTypes: ["B", "S"]})}), ["S", "B"]);
		assert.deepEqual(FaleriaUtil.getDamageTypes({}), []);
		assert.equal(lines({...weapon, range: "20/60", ammoType: "pellet"})[1], "range 20/60 ft., uses pellet");
		assert.match(lines({...weapon, ammoType: "arrow|phb"})[1], /^uses <a [^>]*>arrow<\/a>$/);
		assert.equal(lines({...weapon, source: "PHB", ammoType: "arrow|phb"})[1], "", "official ones stay as they are");
	} finally {
		site.BrewUtil2 = before;
	}
});

test("categories of armor and tools: the same on the site as in the editor and the character app", () => {
	const tools = [...readJson("data/items.json").item, ...readJson("data/items-base.json").baseitem].filter(isTool);
	assert.ok(tools.length > 40);
	for (const it of tools) assert.equal(FaleriaUtil.getItemCategory(it), `${toolCategoryOf(it)} tool`, it.name);
	const item = {type: "LA", _textTypes: ["light armor"], _entrySubType: "", ...inRules({armorCategory: "woven"})};
	FaleriaUtil.addItemCategory(item);
	FaleriaUtil.addItemCategory(item);
	assert.deepEqual([item._textTypes, item._entrySubType], [["light armor", "woven armor"], "woven armor"]);
	assert.equal(FaleriaUtil.getItemCategory({type: "M"}), null);
	assert.equal(FaleriaUtil.getItemCategory({name: "Sickle", type: "T", ...inRules({toolCategory: "harvesting"})}), "harvesting tool");
});

test("races: a larger bonus instead of the usual ones, and subraces with ability scores of their own", () => {
	const weighted = weights => ({choose: {weighted: {from: ["str", "con"], weights}}});
	const race = {name: "Dwarf", source: "FBG", entries: [], ability: [{con: 2}], ...inRules({statBonuses: [{con: 3}, {str: 3}]})};
	const textOf = ent => Renderer.race.getRaceRenderableEntriesMeta(ent, {styleHint: "classic"}).entryAttributes.items[0].entry;
	assert.match(textOf(race), /^Con(stitution)? \+2; or instead, \+3 to Constitution or Strength$/);
	const subrace = {name: "Deep", source: "FBG", raceName: "Dwarf", raceSource: "FBG", ability: [weighted([2, 1]), weighted([1, 1, 1])], entries: [], ...inRules({picks: []})};
	const merged = Renderer.race.mergeSubraces([{...race, subraces: [subrace]}]).find(it => it._subraceName === "Deep");
	assert.equal(merged.ability.length, 2);
	assert.match(textOf(merged), /; or instead, \+3 to Constitution or Strength$/, "what its race allows stays");
});

test("distances in meters, or in both", () => {
	const cases = [
		["Range 30 ft.", "Range 9 m", "Range 30 ft. (9 m)"],
		["within 30 ft. The target", "within 9 m. The target", "within 30 ft. (9 m). The target"],
		["a 5-foot-radius sphere", "a 1.5-meter-radius sphere", "a 5-foot-radius (1.5 m) sphere"],
		["80/320 ft.", "24/96 m", "80/320 ft. (24/96 m)"],
		["10- to 30-foot", "3- to 9-meter", "10- to 30-foot (3 to 9 m)"],
		["5, 10, or 15 feet", "1.5, 3, or 4.5 meters", "5, 10, or 15 feet (1.5, 3, or 4.5 m)"],
		["DC 13, 1,000 feet away.", "DC 13, 300 meters away.", "DC 13, 1,000 feet (300 m) away."],
		["1 mile, 3 inches and 2\u00BD gallons", "1.5 kilometers, 7.5 centimeters and 10 liters", "1 mile (1.5 km), 3 inches (7.5 cm) and 2\u00BD gallons (10 L)"],
		["on foot, with 2 feats", "on foot, with 2 feats", "on foot, with 2 feats"],
	];
	for (const [txt, meters, both] of cases) assert.deepEqual([FaleriaUtil.getDistanceText(txt, "ft"), FaleriaUtil.getDistanceText(txt, "m"), FaleriaUtil.getDistanceText(txt, "both")], [txt, meters, both]);
});
