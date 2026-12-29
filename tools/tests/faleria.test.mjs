import assert from "node:assert/strict";
import {test} from "node:test";
import {getType} from "../editor/types/index.js";
import {SCHOOLS} from "../../characters/model/choices.js";
import {site} from "./site.mjs";
import {colored} from "../shared/symbols.js";

/** What `js/faleria.js` and the hooks of `node/faleria-patch.js` add to the site. */

const {Parser, Renderer, UrlUtil} = site;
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
