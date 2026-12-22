import {
	CUSTOM, FormError, asList, blocks, choice, clone, commaList, field, group, hasOnly, integer, isObject, isSame, parseCommaList, parseNumber, part, setKey, text,
} from "../fields.js";
import {loreSection, makeType, nameField, section} from "./base.js";

const titled = list => list.map(it => [it, it[0].toUpperCase() + it.slice(1)]);

const ABILITIES = ["str", "dex", "con", "int", "wis", "cha"];
const SIZES = [["T", "Tiny"], ["S", "Small"], ["M", "Medium"], ["L", "Large"], ["H", "Huge"], ["G", "Gargantuan"]];
const CREATURE_TYPES = titled(["aberration", "beast", "celestial", "construct", "dragon", "elemental", "fey", "fiend", "giant", "humanoid", "monstrosity", "ooze", "plant", "undead"]);
const ALIGNMENTS = [
	[["L", "G"], "Lawful good"], [["N", "G"], "Neutral good"], [["C", "G"], "Chaotic good"],
	[["L", "N"], "Lawful neutral"], [["N"], "Neutral"], [["C", "N"], "Chaotic neutral"],
	[["L", "E"], "Lawful evil"], [["N", "E"], "Neutral evil"], [["C", "E"], "Chaotic evil"],
	[["U"], "Unaligned"], [["A"], "Any alignment"],
];
const CRS = ["0", "1/8", "1/4", "1/2", ...Array.from({length: 30}, (_, i) => String(i + 1))].map(it => [it, it]);
const TERRAINS = titled(["arctic", "coastal", "desert", "forest", "grassland", "hill", "mountain", "swamp", "underdark", "underwater", "urban", "any"]);
const PLANAR = "planar, "; // other environments are planes: "planar, feywild"
const SPEEDS = ["walk", "fly", "swim", "climb", "burrow"];

const isInt = val => Number.isInteger(val);
const isBonus = val => typeof val === "string" && /^[+-]\d+$/.test(val);

// ----- Basics -----

const size = {
	...field("size", "Size", choice(SIZES)),
	read: ent => ent.size?.length === 1 && SIZES.some(([v]) => v === ent.size[0]) ? ent.size[0] : CUSTOM,
	write: (out, val) => { out.size = [val]; },
	blank: "M",
};

const type = group("type", "Type", [
	part("type", "Type", choice(CREATURE_TYPES)),
	part("tags", "Tags", commaList, {hint: "goblinoid"}),
], {
	read: ({type: val}) => {
		const {type: kind, tags} = isObject(val) ? val : {type: val};
		if (isObject(val) && !hasOnly(val, ["type", "tags"])) return CUSTOM;
		const tagText = commaList.read(tags);
		return tagText !== CUSTOM && CREATURE_TYPES.some(([v]) => v === kind) ? {type: kind, tags: tagText} : CUSTOM;
	},
	write: (out, {type: kind, tags}, {type: orig}) => {
		const list = parseCommaList(tags);
		if (list.length) out.type = {...(isObject(orig) ? orig : {}), type: kind, tags: list};
		else out.type = isObject(orig) && isSame(Object.keys(orig), ["type"]) ? {type: kind} : kind;
	},
});

const cr = group("cr", "Challenge rating", [
	part("cr", "Challenge rating", choice([[null, "None (scales with you)"], ...CRS])),
	part("lair", "CR in its lair", choice([[null, "Same"], ...CRS])),
], {
	read: ({cr: val}) => {
		const hasLair = isObject(val) && isSame(Object.keys(val).sort(), ["cr", "lair"]);
		const out = hasLair ? val : {cr: val ?? null, lair: null};
		const isKnown = it => CRS.some(([v]) => v === it);
		return (hasLair ? isKnown(out.cr) && isKnown(out.lair) : out.cr === null || isKnown(out.cr)) ? {cr: out.cr, lair: out.lair} : CUSTOM;
	},
	write: (out, val) => {
		if (val.lair !== null && val.cr === null) throw new FormError("A creature with a lair CR needs a normal CR too.");
		setKey(out, "cr", val.lair === null ? val.cr : {cr: val.cr, lair: val.lair});
	},
});

const token = {
	id: "token",
	label: "Token",
	widget: "picture",
	hint: "The round picture next to the stat block.",
	blank: {url: ""},
	/** {url} of an own picture, or {url: "", from} if the entry shows another creature's token. */
	read: ent => {
		if (isObject(ent.tokenHref) && ent.tokenHref.type === "external" && hasOnly(ent.tokenHref, ["type", "url"]) && typeof ent.tokenHref.url === "string") return {url: ent.tokenHref.url};
		if (ent.tokenHref != null || ent.tokenUrl) return CUSTOM;
		if (ent.token?.name) return {url: "", from: `${ent.token.name} (${ent.token.source ?? ""})`};
		return ent.hasToken ? {url: "", from: "an official token with this name"} : {url: ""};
	},
	write: (out, {url, from}) => {
		if (from) return;
		for (const k of ["tokenHref", "token", "tokenUrl", "hasToken"]) delete out[k];
		if (url) out.tokenHref = {type: "external", url};
	},
};

// ----- Combat -----

const ac = group("ac", "Armor Class", [
	part("ac", "Armor Class", integer, {isShort: true}),
	part("from", "Armor from", commaList, {hint: "natural armor", isGrow: true}),
], {
	isWide: true,
	read: ({ac: val}) => {
		const only = Array.isArray(val) && val.length === 1 ? val[0] : null;
		if (isInt(only)) return {ac: String(only), from: ""};
		if (!isObject(only) || !hasOnly(only, ["ac", "from"]) || !isInt(only.ac)) return CUSTOM;
		const from = commaList.read(only.from);
		return from === CUSTOM ? CUSTOM : {ac: String(only.ac), from};
	},
	write: (out, val) => {
		const num = parseNumber(val.ac, "Armor Class", {isRequired: true, isInteger: true});
		const from = parseCommaList(val.from);
		out.ac = [from.length ? {ac: num, from} : num];
	},
});

const hp = group("hp", "Hit Points", [
	part("average", "Hit Points", integer, {isShort: true}),
	part("formula", "Formula", text, {hint: "2d8 + 2"}),
	part("special", "Or as text", text, {hint: "5 + five times your druid level", isGrow: true}),
], {
	isWide: true,
	read: ({hp: val}) => {
		if (!isObject(val)) return CUSTOM;
		if (hasOnly(val, ["average", "formula"]) && isInt(val.average) && typeof (val.formula ?? "") === "string") return {average: String(val.average), formula: val.formula ?? "", special: ""};
		if (isSame(Object.keys(val), ["special"]) && typeof val.special === "string" && val.special && val.special === val.special.trim()) return {average: "", formula: "", special: val.special};
		return CUSTOM;
	},
	write: (out, val) => {
		const [average, formula, special] = [val.average, val.formula, val.special].map(it => it.trim());
		if (special) {
			if (average || formula) throw new FormError("Hit Points: fill in either the number and formula, or the special text, not both.");
			out.hp = {special};
			return;
		}
		out.hp = {average: parseNumber(average, "Hit Points", {isRequired: true, isInteger: true}), ...(formula ? {formula} : {})};
	},
});

/** 30, or 30 (hover) for {number: 30, condition: "(hover)"} */
function speedToText (val) {
	if (isInt(val)) return String(val);
	const isNoted = isObject(val) && isSame(Object.keys(val).sort(), ["condition", "number"]) && isInt(val.number)
		&& typeof val.condition === "string" && val.condition && val.condition === val.condition.trim();
	return isNoted ? `${val.number} ${val.condition}` : null;
}

function textToSpeed (txt, label) {
	if (!txt.trim()) return undefined;
	const [, num, condition] = /^(\d+)(?:\s*(?:ft\.?|feet))?(?:\s+(.+))?$/.exec(txt.trim()) ?? [];
	if (!num) throw new FormError(`${label} must be a number of feet, optionally followed by a note: 30  or  30 (hover)`);
	return condition ? {number: Number(num), condition: condition.trim()} : Number(num);
}

const speed = group("speed", "Speed in feet", [
	...titled(SPEEDS).map(([id, label]) => part(id, label, text, {isShort: true})),
	{id: "hover", label: "Can hover", widget: "check", blank: false},
], {
	isWide: true,
	isLabelled: true,
	hint: "Add a note after the number if needed, such as 30 (hover).",
	read: ({speed: val}) => {
		if (!isObject(val) || !hasOnly(val, [...SPEEDS, "canHover"]) || (val.canHover ?? true) !== true) return CUSTOM;
		const out = Object.fromEntries(SPEEDS.map(k => [k, k in val ? speedToText(val[k]) : ""]));
		return Object.values(out).includes(null) ? CUSTOM : {...out, hover: !!val.canHover};
	},
	write: (out, val) => {
		out.speed = {};
		for (const [k, label] of titled(SPEEDS)) {
			const feet = textToSpeed(val[k], `${label} speed`);
			if (feet !== undefined) out.speed[k] = feet;
		}
		if (val.hover) out.speed.canHover = true;
	},
});

// ----- Abilities, skills and defenses -----

const scores = ABILITIES.map(ab => field(ab, ab.toUpperCase(), integer));

const save = group("save", "Saving throws", ABILITIES.map(ab => part(ab, ab.toUpperCase(), text)), {
	read: ({save: val}) => {
		if (val != null && !(isObject(val) && hasOnly(val, ABILITIES) && Object.values(val).every(isBonus))) return CUSTOM;
		return Object.fromEntries(ABILITIES.map(ab => [ab, val?.[ab] ?? ""]));
	},
	write: (out, val) => {
		const saves = {};
		for (const ab of ABILITIES) {
			const bonus = val[ab].trim();
			if (bonus && !isBonus(bonus)) throw new FormError(`${ab.toUpperCase()} save must look like +5 or -1 (got "${bonus}").`);
			setKey(saves, ab, bonus);
		}
		setKey(out, "save", saves);
	},
});

const skill = {
	...field("skill", "Skills", text, {hint: "perception +5, stealth +6"}),
	read: ({skill: val}) => {
		if (val == null) return "";
		const isKnown = isObject(val) && Object.entries(val).every(([k, v]) => !k.includes(",") && k === k.toLowerCase().trim() && isBonus(v));
		return isKnown ? Object.entries(val).map(([k, v]) => `${k} ${v}`).join(", ") : CUSTOM;
	},
	write: (out, val) => {
		const skills = {};
		for (const it of parseCommaList(val)) {
			const [, name, bonus] = /^(.+?)\s+([+-]\d+)$/.exec(it) ?? [];
			if (!name) throw new FormError(`Skills: "${it}" should look like "perception +5".`);
			skills[name.trim().toLowerCase()] = bonus;
		}
		setKey(out, "skill", skills);
	},
};

// Resistance to all physical damage from non-magical attacks, in any of the official wordings, and the one stored here
const isNonmagical = it => isObject(it) && isSame(Object.keys(it).sort(), ["cond", "note", "resist"]) && it.cond === true && Array.isArray(it.resist)
	&& isSame([...it.resist].sort(), ["bludgeoning", "piercing", "slashing"]) && /^from non-?magical (attacks|weapons)$/.test(it.note);
const NONMAGICAL = {resist: ["bludgeoning", "piercing", "slashing"], note: "from non-magical weapons", cond: true};
const NONMAGICAL_TYPED = /(^|,)\s*bludgeoning\s*,\s*piercing,?\s*and slashing from non-?magical (attacks|weapons)\s*(?=,|$)/gi;

const resist = group("resist", "Resistances", [
	part("text", "Resistances", commaList, {hint: "fire, poison", isGrow: true}),
	{id: "nonmagical", label: "Bludgeoning, piercing and slashing from non-magical weapons", widget: "check", blank: false},
], {
	isWide: true,
	read: ({resist: val}) => {
		const txt = commaList.read(Array.isArray(val) ? val.filter(it => !isNonmagical(it)) : val);
		return txt === CUSTOM ? CUSTOM : {text: txt, nonmagical: asList(val).some(isNonmagical)};
	},
	write: (out, val, orig) => {
		const ticked = asList(orig.resist).filter(isNonmagical);
		const typed = parseCommaList(val.nonmagical ? val.text.replace(NONMAGICAL_TYPED, "") : val.text);
		if (val.nonmagical === !!ticked.length && isSame(typed, asList(orig.resist).filter(it => !isNonmagical(it)))) return; // keep the order
		setKey(out, "resist", [...typed, ...(val.nonmagical ? ticked.length ? ticked : [clone(NONMAGICAL)] : [])]);
	},
});

// ----- Environment -----

const environment = group("environment", "Environment", [
	{id: "terrains", label: "", widget: "checks", options: TERRAINS, blank: []},
	part("planes", "Planes", text, {hint: "feywild, abyss", isGrow: true}),
], {
	isWide: true,
	read: ({environment: val}) => {
		if (val == null) return {terrains: [], planes: ""};
		if (!Array.isArray(val) || !val.every(it => typeof it === "string") || new Set(val).size !== val.length) return CUSTOM;
		const isPlane = it => it.startsWith(PLANAR);
		const planes = commaList.read(val.filter(isPlane).map(it => it.slice(PLANAR.length)));
		if (planes === CUSTOM || !val.every(it => isPlane(it) || TERRAINS.some(([v]) => v === it))) return CUSTOM;
		return {terrains: TERRAINS.map(([v]) => v).filter(it => val.includes(it)), planes};
	},
	write: (out, val, {environment: orig}) => {
		const list = [...TERRAINS.map(([v]) => v).filter(it => val.terrains.includes(it)), ...parseCommaList(val.planes).map(it => `${PLANAR}${it.toLowerCase()}`)];
		const isReordered = Array.isArray(orig) && isSame([...orig].sort(), [...list].sort());
		setKey(out, "environment", isReordered ? clone(orig) : list);
	},
});

// ----- The type -----

const BLOCKS = [["trait", "Traits"], ["action", "Actions"], ["bonus", "Bonus actions"], ["reaction", "Reactions"], ["legendary", "Legendary actions"]];

const crOf = ent => isObject(ent.cr) ? ent.cr.cr : ent.cr;

export const creature = makeType({
	prop: "monster",
	label: "Creature",
	plural: "Creatures",
	canCopy: true,
	sections: [
		section("Basics", [nameField, size, type, field("alignment", "Alignment", choice(ALIGNMENTS)), cr, token]),
		section("Combat", [ac, hp, speed]),
		section("Abilities", [...scores, save], {layout: "abilities", hint: "Fill in a save only if the creature is proficient in it."}),
		section("Skills and senses", [
			skill,
			field("senses", "Senses", commaList, {hint: "darkvision 60 ft."}),
			field("languages", "Languages", commaList, {hint: "Common, Elvish"}),
			field("passive", "Passive Perception", integer, {isShort: true}),
		]),
		section("Defenses", [
			resist,
			field("immune", "Immunities", commaList, {hint: "fire, poison"}),
			field("vulnerable", "Vulnerabilities", commaList, {hint: "cold"}),
			field("conditionImmune", "Condition immunities", commaList, {hint: "charmed, frightened"}),
		]),
		section("Traits and actions", BLOCKS.map(([id, label]) => blocks(id, label)), {layout: "tabs"}),
		section("Environment", [environment], {isFolded: true}),
		loreSection,
	],
	template: {
		size: ["M"],
		type: "humanoid",
		alignment: ["N"],
		ac: [12],
		hp: {average: 11, formula: "2d8 + 2"},
		speed: {walk: 30},
		str: 10,
		dex: 12,
		con: 12,
		int: 10,
		wis: 10,
		cha: 10,
		passive: 10,
		languages: ["Common"],
		cr: "1/4",
		action: [{name: "Club", entries: ["{@atk mw} {@hit 2} to hit, reach 5 ft., one target. {@h}3 ({@damage 1d4}) bludgeoning damage."]}],
	},
	info: ent => ent._copy ? `based on ${ent._copy.name}` : crOf(ent) ? `CR ${crOf(ent)}` : "",
});
