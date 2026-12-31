import {ABILITY_NAMES, ARMORS, WEAPONS} from "./options.js";
import {ANY_TOOLS, armors, grantPointers, skillChoices, toolsInRules, weapons} from "./grants.js";
import {CUSTOM, choice, clone, entries, field, group, integer, list, parseNumber, part, setKey} from "../fields.js";
import {description, filter, loreSection, makeType, nameField, section} from "./base.js";
import {effectsSection, readRules, setRule} from "./effects.js";
import {entriesToText, textToEntries} from "../../shared/text.js";

/**
 * Aspirations: what a character is at level 0, and what it keeps from that. To the site, one is a character creation option
 * of the kind "Aspiration". The character app needs more than its text, so everything is stored in `foundryFlags.faleria.aspiration`,
 * and the text is written from that. The other kinds (dark gifts, character secrets...) only have a text.
 *
 *   {about, hd, proficiencyBonus, armorProficiencies, weaponProficiencies, toolProficiencies, savingThrowProficiencies, skillProficiencies,
 *    startingEquipment, features, levelsUpTo, keeps, feats}
 */

export const ASPIRATION = "Aspiration";
const KINDS = [[ASPIRATION, "Aspiration (level 0)"], ["DG", "Dark gift"], ["SG", "Supernatural gift"], ["CS", "Character secret"], ["RF:B", "Replacement feature (background)"], ["OF", "Optional feature"]];

const isAspiration = ent => [ent.optionType].flat().includes(ASPIRATION);
const readData = ent => readRules(ent).aspiration ?? {};

/* ----- The text on the site ----- */

const joinOr = names => names.length > 1 ? `${names.slice(0, -1).join(", ")} or ${names.at(-1)}` : names.join("");
const nameOf = id => ABILITY_NAMES.find(([it]) => it === id)?.[1] ?? id;

/** "Strength or Dexterity", from what the character app reads. `any` are the [key, singular, plural] of what is left to the player. */
function describeGrants ([given] = [], toName, any = []) {
	if (!given) return "None";
	const {choose, ...rest} = given;
	const out = Object.entries(rest).map(([key, val]) => {
		if (typeof val !== "number") return toName(key);
		const [, one, many] = any.find(([it]) => it === key) ?? [key, key, key];
		return `${val} ${val > 1 ? many : one} of your choice`;
	});
	if (choose) out.push(`${choose.count > 1 ? `${choose.count} of ` : ""}${joinOr(choose.from.map(toName))}`);
	return out.join(", ");
}
const toSkillTag = name => `{@skill ${name.replace(/\b[a-z]/g, it => it.toUpperCase()).replace(" Of ", " of ")}}`;
/** "light" -> "Light armor", "longsword|phb" -> "{@item longsword|phb}" */
const nameFrom = options => key => key.includes("|") ? `{@item ${key}}` : options.find(([it]) => it === key)?.[1] ?? key.replace(/^./, it => it.toUpperCase());

function describeItem (it) {
	if (it.value) return `${it.value / 100} gp`;
	const count = it.quantity > 1 ? `${it.quantity} × ` : "";
	return `${count}${it.item ? `{@item ${it.item}}` : it.special}`;
}

function writeText (out) {
	if (!isAspiration(out)) return;
	const data = readData(out);
	const {faces = 6} = data.hd ?? {};
	const facts = [
		["Hit Dice", `1d${faces}`],
		["Hit Points at Level 0", `${faces} + your Constitution modifier`],
		["Proficiency Bonus", `+${data.proficiencyBonus ?? 1}`],
		...(data.armorProficiencies ? [["Armor", describeGrants(data.armorProficiencies, key => ARMORS.some(([it]) => it === key) ? nameFrom(ARMORS)(key) : `${nameFrom([])(key)} armor`)]] : []),
		...(data.weaponProficiencies ? [["Weapons", describeGrants(data.weaponProficiencies, nameFrom(WEAPONS))]] : []),
		...(data.toolProficiencies ? [["Tools", describeGrants(data.toolProficiencies, nameFrom([]), ANY_TOOLS)]] : []),
		["Saving Throws", describeGrants(data.savingThrowProficiencies, nameOf)],
		["Skills", describeGrants(data.skillProficiencies, toSkillTag, [["any", "skill", "skills"]])],
		["Equipment", `${(data.startingEquipment?.[0]._ ?? []).map(describeItem).join(", ") || "None"}, in addition to that of your background`],
	];
	const classes = (data.levelsUpTo ?? []).map(it => `{@class ${it}}`);
	const kept = [...data.keeps ?? [], ...(data.feats?.length ? [{name: "Feat", entries: [`Upon reaching level 1, choose one of these feats: ${joinOr(data.feats.map(it => `{@feat ${it}}`))}.`]}] : [])];
	const toBlock = it => ({type: "entries", name: it.name, entries: clone(it.entries ?? [])});
	out.entries = [
		...clone(data.about ?? []),
		{type: "list", style: "list-hang-notitle", items: facts.map(([name, entry]) => ({type: "item", name: `${name}:`, entry}))},
		...(data.features?.length ? [{type: "entries", name: "At Level 0", entries: ["You have this only until you reach level 1.", ...data.features.map(toBlock)]}] : []),
		...(classes.length ? [{type: "entries", name: "Levels Up To", entries: [`Upon reaching level 1, you take ${classes.length > 1 ? "one of these classes:" : "the class"} ${joinOr(classes)}.`]}] : []),
		...(kept.length ? [{type: "entries", name: "From Level 1 On", entries: kept.map(toBlock)}] : []),
	];
}

/* ----- Its form ----- */

/** A field that is kept in the data, and that changes the text. */
const stored = spec => ({
	...spec,
	keys: ["foundryFlags", "entries"],
	isShown: isAspirationForm,
	read: ent => isAspiration(ent) ? spec.read(readData(ent)) : clone(spec.blank),
	write: (out, val, orig) => {
		if (!isAspiration(out)) return;
		const data = {...readData(out)};
		spec.write(data, val, readData(orig));
		setRule(out, "aspiration", data);
		writeText(out);
	},
});
const isAspirationForm = ({optionType}) => optionType === CUSTOM || optionType.includes(ASPIRATION);

const basics = stored(group("basics", "Basics", [
	part("faces", "Hit die", choice([4, 6, 8, 10, 12].map(it => [it, `d${it}`]))),
	part("prof", "Proficiency bonus", integer, {isShort: true, placeholder: "1"}),
], {
	read: ({hd, proficiencyBonus}) => ({faces: hd?.faces ?? 6, prof: proficiencyBonus == null ? "" : String(proficiencyBonus)}),
	write: (out, {faces, prof}) => {
		out.hd = {number: 1, faces};
		setKey(out, "proficiencyBonus", parseNumber(prof, "Proficiency bonus", {isInteger: true}));
	},
}));

const saves = stored({
	id: "savingThrowProficiencies",
	label: "Saving throws: one of",
	widget: "checks",
	options: ABILITY_NAMES,
	blank: [],
	isWide: true,
	read: ({savingThrowProficiencies: val}) => {
		if (val == null) return [];
		const [{choose, ...fixed}] = val;
		return choose ? Object.keys(fixed).length || choose.count > 1 ? CUSTOM : clone(choose.from) : Object.keys(fixed).length === 1 ? Object.keys(fixed) : CUSTOM;
	},
	write: (out, val) => setKey(out, "savingThrowProficiencies", val.length > 1 ? [{choose: {from: val}}] : val.length ? [{[val[0]]: true}] : null),
});

const skills = stored(skillChoices("skillProficiencies", {read: ent => ent.skillProficiencies, store: (out, val) => setKey(out, "skillProficiencies", val)}));

/** "2 × rations (1 day)|phb" or "a trinket" <-> how the books write equipment */
const itemToText = it => `${it.quantity > 1 ? `${it.quantity} × ` : ""}${it.item ?? it.special}`;
function textToItem (txt) {
	const [, count, name] = /^(?:(\d+)(?:\s*×\s*|\s+x\s+|\s+))?(.+)$/i.exec(txt.trim());
	return {[name.includes("|") ? "item" : "special"]: name, ...(count > 1 ? {quantity: Number(count)} : {})};
}
const equipment = stored(group("startingEquipment", "Equipment", [
	part("gold", "Gold pieces", integer, {isShort: true, placeholder: "0"}),
	part("items", "Items", list([]), {
		isGrow: true,
		placeholder: "e.g. 2 torches",
		describe: val => typeof val === "string" ? val.split("|")[0] : null,
		browse: {label: "From the books...", title: "Add items", types: ["item", "baseitem", "itemGroup"], toValue: row => `${row.ent.name}|${row.source}`},
	}),
], {
	isWide: true,
	read: ({startingEquipment: val}) => {
		const all = val?.[0]._ ?? [];
		return {gold: String((all.find(it => it.value)?.value ?? 0) / 100 || ""), items: all.filter(it => !it.value).map(itemToText)};
	},
	write: (out, {gold, items}) => {
		const coins = parseNumber(gold, "Gold pieces");
		const all = [...items.map(textToItem), ...(coins ? [{value: Math.round(coins * 100)}] : [])];
		setKey(out, "startingEquipment", all.length ? [{_: all}] : null);
	},
}));

const blocksOf = (id, label, newBlock) => stored({
	id,
	label,
	widget: "blocks",
	isWide: true,
	blank: [],
	newBlock: () => clone(newBlock),
	read: ({[id]: val}) => clone(val ?? []),
	write: (out, val) => setKey(out, id, clone(val)),
});

const about = stored({...description("Description", {isWide: true}), id: "about", read: ent => entriesToText(ent.about) ?? CUSTOM, write: (out, val) => setKey(out, "about", textToEntries(val))});
const feats = stored(field("feats", "Or a feat, one of", list([]), {
	isWide: true,
	describe: val => typeof val === "string" ? val.split("|")[0] : null,
	placeholder: "Pick from the books",
	browse: {label: "From the books...", title: "Feats to choose from", types: ["feat"], toValue: row => `${row.ent.name}|${row.source}`},
}));

const levelsUpTo = stored(field("levelsUpTo", "Levels up to", list([]), {
	isWide: true,
	describe: val => typeof val === "string" ? val.replace(/\|(.*)$/, " ($1)") : null,
	placeholder: "Any class",
	browse: {label: "From the books...", title: "Classes it can level up to", types: ["class"], toValue: row => `${row.ent.name}|${row.source}`},
}));

/** The entries that a list of the data names: when one of them is renamed, the list and the text follow. */
const pointersIn = (ent, key, prop) => (readData(ent)[key] ?? []).map((ref, i, refs) => {
	const [name, source] = ref.split("|");
	return {prop, name, source, move: (...to) => { refs[i] = to.join("|"); writeText(ent); }};
});

const isOther = values => !isAspirationForm(values);
/** The text of the other kinds, which is all they have. */
const plainText = {...description("Description", {isWide: true, isShown: isOther}), id: "plain", keys: ["entries"]};

export const aspiration = makeType({
	prop: "charoption",
	label: "Aspiration",
	plural: "Aspirations and other options",
	files: ["data/charcreationoptions.json"],
	sections: [
		section("Basics", [nameField, field("optionType", "Kind", list(KINDS), {isWide: true})]),
		section("Description", [
			about,
			{...plainText, read: ent => isAspiration(ent) ? "" : entries.read(ent.entries), write: (out, val) => { if (!isAspiration(out)) setKey(out, "entries", textToEntries(val)); }},
		]),
		section("At level 0", [basics, stored(armors()), stored(weapons()), stored(toolsInRules()), saves, skills, equipment, blocksOf("features", "Features, only at level 0", {name: "New feature", entries: ["Describe the feature."]})], {
			isShown: isAspirationForm,
			hint: "The text on the website is written from these.",
		}),
		section("From level 1 on", [levelsUpTo, blocksOf("keeps", "What the character keeps", {name: "From whence you came", entries: ["Describe what the character keeps."]}), feats], {isShown: isAspirationForm}),
		effectsSection({isShown: isAspirationForm, hint: "Only at level 0. What the character keeps can have its own: make it a feat, and fill this in there."}),
		loreSection,
	],
	template: () => {
		const out = {
			optionType: [ASPIRATION],
			entries: [],
			foundryFlags: {faleria: {aspiration: {
				about: ["Describe the aspiration."],
				hd: {number: 1, faces: 6},
				savingThrowProficiencies: [{choose: {from: ["str", "dex"]}}],
				skillProficiencies: [{choose: {from: ["athletics", "acrobatics"], count: 1}}],
				startingEquipment: [{_: [{item: "common clothes|PHB"}, {item: "rations (1 day)|PHB", quantity: 2}, {item: "waterskin|PHB"}, {special: "trinket"}, {value: 500}]}],
				features: [{name: "New feature", entries: ["Describe the feature."]}],
			}}},
		};
		writeText(out);
		return out;
	},
	info: ent => KINDS.find(([id]) => [ent.optionType].flat().includes(id))?.[1].replace(/ \(.*/, "") ?? "",
	filters: [filter("Kind", ent => ent.optionType, KINDS)],
	isLike: ent => !!ent.optionType,
	pointers: ent => [...pointersIn(ent, "levelsUpTo", "class"), ...pointersIn(ent, "feats", "feat"), ...grantPointers(readData(ent)).map(it => ({...it, move: (...to) => { it.move(...to); writeText(ent); }}))],
});
