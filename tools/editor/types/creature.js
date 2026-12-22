import {
	CUSTOM, FormError, asList, blocks, choice, clone, combo, field, group, hasOnly, integer, isObject, isSame, list, parseNumber, part, setKey, text,
} from "../fields.js";
import {loreSection, makeType, nameField, section, toOwn} from "./base.js";

const titled = list => list.map(it => [it, it[0].toUpperCase() + it.slice(1)]);

const ABILITIES = ["str", "dex", "con", "int", "wis", "cha"];
const SIZES = [
	[["T"], "Tiny"], [["S"], "Small"], [["M"], "Medium"], [["L"], "Large"], [["H"], "Huge"], [["G"], "Gargantuan"],
	[["S", "M"], "Small or Medium"], [["H", "G"], "Huge or Gargantuan"],
];
const CREATURE_TYPES = titled(["aberration", "beast", "celestial", "construct", "dragon", "elemental", "fey", "fiend", "giant", "humanoid", "monstrosity", "ooze", "plant", "undead"]);
const TYPE_TAGS = [
	"any race", "human", "elf", "dwarf", "halfling", "gnome", "half-elf", "half-orc", "orc", "tiefling", "dragonborn", "goblinoid", "gnoll", "kobold", "lizardfolk", "yuan-ti", "gith",
	"shapechanger", "lycanthrope", "demon", "devil", "yugoloth", "angel", "titan", "chromatic", "metallic", "gem", "dinosaur", "genie", "ogre", "vampire",
	"bard", "cleric", "druid", "monk", "paladin", "ranger", "sorcerer", "warlock", "wizard",
];
const ALIGNMENTS = [
	[["L", "G"], "Lawful good"], [["N", "G"], "Neutral good"], [["C", "G"], "Chaotic good"],
	[["L", "N"], "Lawful neutral"], [["N"], "Neutral"], [["C", "N"], "Chaotic neutral"],
	[["L", "E"], "Lawful evil"], [["N", "E"], "Neutral evil"], [["C", "E"], "Chaotic evil"],
	[["U"], "Unaligned"], [["A"], "Any alignment"],
	[["L", "NX", "C", "E"], "Any evil alignment"], [["L", "NX", "C", "NY", "E"], "Any non-good alignment"],
	[["NX", "C", "G", "NY", "E"], "Any non-lawful alignment"], [["C", "G", "NY", "E"], "Any chaotic alignment"],
];
const CRS = ["0", "1/8", "1/4", "1/2", ...Array.from({length: 30}, (_, i) => String(i + 1))].map(it => [it, it]);
const DAMAGE_TYPES = titled(["acid", "bludgeoning", "cold", "fire", "force", "lightning", "necrotic", "piercing", "poison", "psychic", "radiant", "slashing", "thunder"]);
const CONDITIONS = titled(["blinded", "charmed", "deafened", "exhaustion", "frightened", "grappled", "incapacitated", "invisible", "paralyzed", "petrified", "poisoned", "prone", "restrained", "stunned", "unconscious", "disease"]);
const SKILLS = {
	"acrobatics": "dex",
	"animal handling": "wis",
	"arcana": "int",
	"athletics": "str",
	"deception": "cha",
	"history": "int",
	"insight": "wis",
	"intimidation": "cha",
	"investigation": "int",
	"medicine": "wis",
	"nature": "int",
	"perception": "wis",
	"performance": "cha",
	"persuasion": "cha",
	"religion": "int",
	"sleight of hand": "dex",
	"stealth": "dex",
	"survival": "wis",
};
const SENSES = ["darkvision 60 ft.", "darkvision 120 ft.", "blindsight 10 ft.", "blindsight 30 ft.", "blindsight 60 ft.", "blindsight 60 ft. (blind beyond this radius)", "tremorsense 60 ft.", "truesight 60 ft.", "truesight 120 ft."];
const LANGUAGES = [
	"Common", "Abyssal", "Celestial", "Deep Speech", "Draconic", "Druidic", "Dwarvish", "Elvish", "Giant", "Gnomish", "Goblin", "Halfling", "Infernal", "Orc", "Primordial", "Sylvan",
	"Thieves' cant", "Undercommon", "all", "telepathy 60 ft.", "telepathy 120 ft.", "any one language (usually Common)", "the languages it knew in life",
	"understands Common but can't speak", "understands the languages of its creator but can't speak",
];
const ARMORS = [
	"natural armor",
	...["padded armor", "leather armor", "studded leather armor", "hide armor", "chain shirt", "scale mail", "breastplate", "half plate armor", "ring mail", "chain mail", "splint armor", "plate armor", "shield"]
		.map(it => [`{@item ${it}|phb}`, it]),
	["{@spell mage armor}", "mage armor"], "Unarmored Defense",
];
const TERRAINS = titled(["arctic", "coastal", "desert", "forest", "grassland", "hill", "mountain", "swamp", "underdark", "underwater", "urban", "any"]);
const PLANAR = "planar, "; // other environments are planes: "planar, feywild"
const PLANES = titled(["feywild", "shadowfell", "astral", "ethereal", "air", "earth", "fire", "water", "elemental chaos", "abyss", "acheron", "beastlands", "gehenna", "limbo", "mechanus", "nine hells", "upper", "lower"]);
const SPEEDS = ["walk", "fly", "swim", "climb", "burrow"];

const isInt = val => Number.isInteger(val);
const isBonus = val => typeof val === "string" && /^[+-]\d+$/.test(val);
const toBonus = num => num < 0 ? String(num) : `+${num}`;

/** An ability check with proficiency, worked out from what is in the form. */
function checkBonus (ability, values) {
	const cr = Number(values.cr?.cr) || 0; // a fraction, or none, has the lowest proficiency bonus
	return Math.floor(((parseInt(values[ability]) || 10) - 10) / 2) + (cr < 5 ? 2 : Math.ceil(cr / 4) + 1);
}

// ----- Basics -----

const type = group("type", "Type", [
	part("type", "Type", combo(CREATURE_TYPES), {symbols: "creature"}),
	part("tags", "Tags", list(TYPE_TAGS), {isGrow: true, used: ent => ent.type?.tags}),
], {
	isWide: true,
	read: ({type: val}) => {
		const {type: kind, tags = [], ...rest} = isObject(val) ? val : {type: val};
		return kind && typeof kind !== "string" ? CUSTOM : {type: combo(CREATURE_TYPES).read(kind), tags: clone(tags), rest};
	},
	write: (out, {type: kind, tags, rest}, {type: orig}) => {
		const name = combo(CREATURE_TYPES).write(kind);
		if (!name && orig == null && !tags.length) return;
		if (!name) throw new FormError("A creature needs a type.");
		const isPlain = !tags.length && isSame(rest ?? {}, {}) && !(isObject(orig) && isSame(Object.keys(orig), ["type"]));
		out.type = isPlain ? name : {type: name, ...(tags.length ? {tags} : {}), ...rest};
	},
});

const alignment = field("alignment", "Alignment", combo(ALIGNMENTS, {
	toText: val => isSame(Object.keys(val[0] ?? {}), ["special"]) && val.length === 1 ? val[0].special : null,
	fromText: txt => [{special: txt}],
}));

const cr = group("cr", "Challenge rating", [
	part("cr", "Challenge rating", combo(CRS), {placeholder: "None"}),
	part("lair", "In its lair", combo(CRS), {placeholder: "The same"}),
	part("xp", "XP", integer, {placeholder: "By its rating"}),
], {
	isWide: true,
	read: ({cr: val}) => {
		const {cr: main = null, lair = null, xp = null, ...rest} = isObject(val) ? val : {cr: val};
		return {cr: main ?? "", lair: lair ?? "", xp: xp === null ? "" : String(xp), rest};
	},
	write: (out, val) => {
		const [main, lair] = [val.cr.trim(), val.lair.trim()];
		const more = {...(lair ? {lair} : {}), ...(val.xp.trim() ? {xp: parseNumber(val.xp, "XP", {isInteger: true})} : {}), ...val.rest};
		const hasMore = Object.keys(more).length > 0;
		if (hasMore && !main) throw new FormError("A creature with a lair rating or its own XP needs a challenge rating too.");
		setKey(out, "cr", hasMore ? {cr: main, ...more} : main);
	},
});

const token = {
	id: "token",
	label: "Token",
	widget: "picture",
	hint: "The round picture next to the stat block.",
	keys: ["tokenHref", "token", "tokenUrl", "hasToken"],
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
		for (const k of token.keys) delete out[k];
		if (url) out.tokenHref = {type: "external", url};
	},
};

// ----- Combat -----

const ac = group("ac", "Armor Class", [
	part("ac", "Armor Class", integer, {isShort: true}),
	part("from", "Armor from", list(ARMORS), {isGrow: true}),
], {
	isWide: true,
	read: ({ac: val}) => {
		const only = Array.isArray(val) && val.length === 1 ? val[0] : null;
		if (isInt(only)) return {ac: String(only), from: []};
		return isObject(only) && hasOnly(only, ["ac", "from"]) && isInt(only.ac) ? {ac: String(only.ac), from: clone(only.from ?? [])} : CUSTOM;
	},
	write: (out, val) => {
		const num = parseNumber(val.ac, "Armor Class", {isRequired: true, isInteger: true});
		out.ac = [val.from.length ? {ac: num, from: clone(val.from)} : num];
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

/** [{name, bonus}]; picking a skill fills in the bonus of a proficient creature. */
const skill = {
	...field("skill", "Skills", list(titled(Object.keys(SKILLS)))),
	symbols: "skill",
	makeItem: (name, values) => ({name, bonus: toBonus(checkBonus(SKILLS[name] ?? "int", values))}),
	read: ({skill: val}) => {
		if (val == null) return [];
		return isObject(val) && Object.values(val).every(isBonus) ? Object.entries(val).map(([name, bonus]) => ({name, bonus})) : CUSTOM;
	},
	write: (out, val) => {
		const skills = {};
		for (const {name, bonus} of val) {
			const num = /^\d+$/.test(bonus.trim()) ? `+${bonus.trim()}` : bonus.trim();
			if (!isBonus(num)) throw new FormError(`${name} needs a bonus like +5 or -1 (got "${bonus}").`);
			skills[name.toLowerCase()] = num;
		}
		setKey(out, "skill", skills);
	},
};

// Resistance to all physical damage from non-magical attacks, in any of the official wordings, and the one stored here
const isNonmagical = it => isObject(it) && isSame(Object.keys(it).sort(), ["cond", "note", "resist"]) && it.cond === true && Array.isArray(it.resist)
	&& isSame([...it.resist].sort(), ["bludgeoning", "piercing", "slashing"]) && /^from non-?magical (attacks|weapons)$/.test(it.note);
const nonmagical = key => ({[key]: ["bludgeoning", "piercing", "slashing"], note: "from non-magical weapons", cond: true});
const NONMAGICAL_LABEL = "Bludgeoning, piercing and slashing from non-magical weapons";

/** The list without "bludgeoning", "piercing and slashing from non-magical weapons", which is how it looks when typed by hand. */
function withoutTypedNonmagical (items) {
	const end = items.findIndex(it => typeof it === "string" && /\bslashing from non-?magical (attacks|weapons)$/i.test(it));
	let start = end;
	while (start > 0 && ["bludgeoning", "piercing"].includes(String(items[start - 1]).toLowerCase())) start--;
	return end < 0 ? items : items.toSpliced(start, end - start + 1);
}

const resist = group("resist", "Resistances", [
	part("items", "Resistances", list(DAMAGE_TYPES), {symbols: "damage", isWide: true}),
	{id: "nonmagical", label: NONMAGICAL_LABEL, widget: "check", blank: false},
], {
	isWide: true,
	read: ({resist: val}) => {
		if (val != null && !Array.isArray(val)) return CUSTOM;
		return {items: clone(asList(val).filter(it => !isNonmagical(it))), nonmagical: asList(val).some(isNonmagical)};
	},
	write: (out, val, {resist: orig}) => {
		const ticked = asList(orig).filter(isNonmagical);
		const items = val.nonmagical ? withoutTypedNonmagical(val.items) : val.items;
		if (val.nonmagical === !!ticked.length && isSame(items, asList(orig).filter(it => !isNonmagical(it)))) return; // keep the order
		setKey(out, "resist", [...items, ...(val.nonmagical ? ticked.length ? ticked : [nonmagical("resist")] : [])]);
	},
});

// ----- Environment -----

const environment = group("environment", "Environment", [
	{id: "terrains", label: "", widget: "checks", options: TERRAINS, blank: []},
	part("planes", "Planes", list(PLANES), {isGrow: true}),
], {
	isWide: true,
	read: ({environment: val}) => {
		if (val == null) return {terrains: [], planes: []};
		if (!Array.isArray(val) || !val.every(it => typeof it === "string") || new Set(val).size !== val.length) return CUSTOM;
		const isPlane = it => it.startsWith(PLANAR);
		if (!val.every(it => isPlane(it) || TERRAINS.some(([v]) => v === it))) return CUSTOM;
		return {terrains: TERRAINS.map(([v]) => v).filter(it => val.includes(it)), planes: val.filter(isPlane).map(it => it.slice(PLANAR.length))};
	},
	write: (out, val, {environment: orig}) => {
		const list = [...TERRAINS.map(([v]) => v).filter(it => val.terrains.includes(it)), ...val.planes.map(it => `${PLANAR}${it.toLowerCase()}`)];
		const isReordered = Array.isArray(orig) && isSame([...orig].sort(), [...list].sort());
		setKey(out, "environment", isReordered ? clone(orig) : list);
	},
});

// ----- Traits and actions -----

const BLOCKS = [["trait", "Traits"], ["action", "Actions"], ["bonus", "Bonus actions"], ["reaction", "Reactions"], ["legendary", "Legendary actions"]];

const spellLists = blocks("spellcasting", "Spells", {
	widget: "spellLists",
	places: BLOCKS,
	/** The numbers of a new list. */
	suggest: (ability, values) => ({dc: 8 + checkBonus(ability, values), hit: checkBonus(ability, values)}),
	bestAbility: values => ["cha", "wis", "int"].reduce((a, b) => (parseInt(values[b]) || 0) > (parseInt(values[a]) || 0) ? b : a),
});

/** How a creature's text can refer to it, the usual way first: "the goblin", or "Strahd" for one with a name of its own. */
function getCallNames (ent) {
	const base = ent.name.split(/[,(]/)[0].trim();
	const first = base.split(" ")[0];
	// Custom creatures aren't marked as having a name of their own, but their text shows it
	const txt = JSON.stringify([ent.trait, ent.action]);
	const isNamed = ent.isNamedCreature || (new RegExp(`\\b${RegExp.escape(first)}\\b`).test(txt) && !new RegExp(`\\bthe ${RegExp.escape(first)}\\b`, "i").test(txt));
	const names = [typeof ent.shortName === "string" && ent.shortName, isNamed && first, base, !isNamed && base.split(" ").at(-1)].filter(Boolean);
	return [...new Set(names.map(it => isNamed ? it : `the ${it.toLowerCase()}`))];
}

// ----- The type -----

const crOf = ent => isObject(ent.cr) ? ent.cr.cr : ent.cr;

export const creature = makeType({
	prop: "monster",
	label: "Creature",
	plural: "Creatures",
	index: "data/bestiary/index.json",
	canCopy: true,
	sections: [
		section("Basics", [nameField, type, field("size", "Size", choice(SIZES)), alignment, cr, token]),
		section("Combat", [ac, hp, speed]),
		section("Abilities", [...scores, save], {layout: "abilities", hint: "Fill in a save only if the creature is proficient in it."}),
		section("Skills and senses", [
			{...skill, isWide: true},
			field("senses", "Senses", list(SENSES), {used: ent => ent.senses, isWide: true}),
			field("languages", "Languages", list(LANGUAGES), {used: ent => ent.languages, isWide: true}),
			field("passive", "Passive Perception", integer, {isShort: true}),
		]),
		section("Defenses", [
			resist,
			field("immune", "Immunities", list([...DAMAGE_TYPES, [nonmagical("immune"), NONMAGICAL_LABEL]]), {symbols: "damage", isWide: true}),
			field("vulnerable", "Vulnerabilities", list(DAMAGE_TYPES), {symbols: "damage", isWide: true}),
			field("conditionImmune", "Condition immunities", list(CONDITIONS), {symbols: "condition", isWide: true}),
		]),
		section("Traits and actions", [...BLOCKS.map(([id, label]) => blocks(id, label)), spellLists], {layout: "tabs"}),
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
	getCallNames,
	/** An official token goes by the creature's name, so a copy has to say whose it shows. */
	toOwn: (ent, source) => ({...toOwn(ent, source), ...(ent.hasToken && !ent.token && !ent.tokenUrl ? {token: {name: ent.name, source: ent.source}} : {})}),
});
