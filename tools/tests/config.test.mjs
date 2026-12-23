import assert from "node:assert/strict";
import {test} from "node:test";
import {ChangedOnDiskError} from "../editor/store.js";
import {SiteConfig, getHideRows} from "../editor/config.js";
import {getType} from "../editor/types/index.js";
import {readJson, site} from "./site.mjs";

/** A config in memory. `disk.data` is what the file holds, which other programs can change too. */
async function pMakeConfig (data) {
	const disk = {data, version: 1};
	const config = new SiteConfig({
		pLoad: async () => structuredClone(disk),
		pSave: async (path, data, version) => {
			if (version !== disk.version) throw new ChangedOnDiskError(path);
			Object.assign(disk, {data: structuredClone(data), version: version + 1});
			return disk.version;
		},
	});
	await config.pLoad();
	return {config, disk};
}

const spell = getType("spell");
const rowOf = (name, source = "PHB") => ({category: "spell", source, name});

test("why an entry is hidden", async () => {
	const {config} = await pMakeConfig({disabledSources: ["XGE"], disabledEntries: [rowOf("Fireball"), {category: "race", source: "PHB"}, {category: "deity", source: "PHB", name: "Zeus", pantheon: "Greek"}]});
	assert.equal(config.whyHidden(spell, {name: "fireball"}, "phb"), "entry");
	assert.equal(config.whyHidden(spell, {name: "Frost"}, "PHB"), null);
	assert.equal(config.whyHidden(spell, {name: "Fireball"}, "XPHB"), null);
	assert.equal(config.whyHidden(spell, {name: "Frost"}, "xge"), "book");
	assert.equal(config.whyHidden(getType("race"), {name: "Elf"}, "PHB"), "section");
	assert.equal(config.whyHidden(getType("subrace"), {name: "High", raceName: "Elf"}, "PHB"), "section"); // to the site it is a race
	assert.equal(config.whyHidden(getType("deity"), {name: "Zeus", pantheon: "Greek"}, "PHB"), "entry");
	assert.equal(config.whyHidden(getType("deity"), {name: "Zeus", pantheon: "Roman"}, "PHB"), null);
});

test("hiding, showing and undoing", async () => {
	const {config, disk} = await pMakeConfig({disabledEntries: [rowOf("Fireball")], disabledSources: []});
	const undo = await config.pSetEntries([rowOf("Frost"), rowOf("Alarm", "AAG"), rowOf("FIREBALL")], true);
	assert.deepEqual(disk.data.disabledEntries.map(it => it.name.toLowerCase()), ["alarm", "fireball", "frost"]); // by book, then by name
	await config.pChange(undo);
	assert.deepEqual(disk.data.disabledEntries.map(it => it.name.toLowerCase()), ["fireball"]);

	// A whole section needs only one row, which takes the place of the others
	const undoSection = await config.pSetSection([spell], "PHB", [rowOf("Fireball"), rowOf("Frost")], true);
	assert.deepEqual(disk.data.disabledEntries, [{category: "spell", source: "PHB"}]);
	await config.pChange(undoSection);
	assert.equal(disk.data.disabledEntries.length, 1);
	assert.equal(disk.data.disabledEntries[0].name.toLowerCase(), "fireball");
	await config.pSetSection([spell], "PHB", [rowOf("Fireball"), rowOf("Frost")], false);
	assert.deepEqual(disk.data.disabledEntries, []);
	// The site has no section for subraces
	await config.pSetSection([getType("subrace")], "PHB", [{category: "race", source: "PHB", name: "Elf (High)"}], true);
	assert.deepEqual(disk.data.disabledEntries, [{category: "race", source: "PHB", name: "Elf (High)"}]);
});

test("books: hidden, in the Faleria group, and their colors", async () => {
	const {config, disk} = await pMakeConfig({disabledSources: ["XGE"], other: "stays"});
	await config.pSetBooks(["MM", "aag"], true);
	await config.pSetTagged("Own", true);
	await config.pSetColor("PHB", "#112233");
	await config.pSetColor("AAG", "#445566");
	assert.deepEqual(disk.data, {disabledSources: ["aag", "MM", "XGE"], other: "stays", faleriaSources: ["Own"], sourceColors: {AAG: "#445566", PHB: "#112233"}});
	assert.ok(config.isTagged("own"));
	await config.pSetColor("PHB", null);
	await config.pSetColor("AAG", null);
	assert.ok(!("sourceColors" in disk.data));
	const {version} = disk;
	await config.pSetBooks(["MM"], true); // nothing to change, so nothing to save
	assert.equal(disk.version, version);
});

test("changes from elsewhere are kept, and quick clicks don't get in each other's way", async () => {
	const {config, disk} = await pMakeConfig({disabledSources: ["XGE"]});
	Object.assign(disk, {data: {disabledSources: ["XGE", "TCE"]}, version: 7});
	await Promise.all(["MM", "DMG", "PHB"].map(id => config.pSetBooks([id], true)));
	assert.deepEqual(disk.data.disabledSources, ["DMG", "MM", "PHB", "TCE", "XGE"]);
	assert.ok(config.isBookHidden("TCE"));
});

test("the site finds the entries that the rows name", () => {
	const hashOf = row => site.UrlUtil.URL_TO_HASH_BUILDER[row.category](row);
	const elf = readJson("data/races.json").subrace.find(it => it.name === "High" && it.raceName === "Elf" && it.source === "PHB");
	assert.equal(getHideRows(getType("subrace"), elf, "PHB")[0].name, "Elf (High)");
	assert.equal(getType("subrace").toHideRow({name: "Black", raceName: "Dragonborn (Chromatic)"}, "FTD").name, "Dragonborn (Chromatic; Black)");
	assert.equal(getType("subrace").toHideRow({raceName: "Human"}, "PHB").name, "Human");
	const deity = readJson("data/deities.json").deity[0];
	assert.equal(hashOf(getHideRows(getType("deity"), deity, deity.source)[0]), site.UrlUtil.URL_TO_HASH_BUILDER.deity(deity));
	const {subclass: [subclass], subclassFeature} = readJson("data/class/class-fighter.json");
	const [own, feature] = getHideRows(getType("subclass"), {...subclass, _features: [subclassFeature[0]]}, subclass.source);
	assert.equal(hashOf(own), site.UrlUtil.URL_TO_HASH_BUILDER.subclass(subclass));
	assert.equal(hashOf(feature), site.UrlUtil.URL_TO_HASH_BUILDER.subclassFeature(subclassFeature[0]));
	assert.deepEqual(getHideRows(getType("itemProperty"), {name: "x"}, "Own"), []);
});
