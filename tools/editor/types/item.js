import {CUSTOM, FormError, choice, combo, field, flag, group, hasOnly, integer, list, number, parseNumber, part, same, setKey, text} from "../fields.js";
import {BONUSES, DAMAGE_TYPES, DICE} from "./options.js";
import {effectsSection, inRules} from "./effects.js";
import {conditionList, damageList, description, filter, loreSection, makeType, nameField, ownArmorCategories, ownOptions, section, toOwn} from "./base.js";
import * as versions from "./item-versions.js";
import {ARMOR_CATEGORIES, TOOL_CATEGORIES} from "../../../characters/model/item-kinds.js";

// ----- Types and properties: each edition of the rules has its own -----

// [code, name, book in the 2014 rules (none: the Player's Handbook), book in the 2024 rules]
const KINDS = [
	["M", "Melee weapon", "", "XPHB"], ["R", "Ranged weapon", "", "XPHB"], ["A", "Ammunition", "", "XPHB"], ["AF", "Ammunition for firearms", "DMG", "XDMG"],
	["LA", "Light armor", "", "XPHB"], ["MA", "Medium armor", "", "XPHB"], ["HA", "Heavy armor", "", "XPHB"], ["S", "Shield", "", "XPHB"],
	["P", "Potion", "", "XPHB"], ["RG", "Ring", "DMG", "XDMG"], ["RD", "Rod", "DMG", "XDMG"], ["WD", "Wand", "DMG", "XDMG"], ["SC", "Scroll", "DMG", "XPHB"],
	["SCF", "Spellcasting focus", "", "XPHB"], ["G", "Adventuring gear", "", "XPHB"], ["T", "Tool", "", "XPHB"], ["AT", "Artisan's tools", "", "XPHB"], ["INS", "Instrument", "", "XPHB"],
	["GS", "Gaming set", "", "XPHB"], ["FD", "Food and drink", "", "XPHB"], ["EXP", "Explosive", "DMG", "XDMG"], ["TAH", "Tack and harness", "", "XPHB"], ["MNT", "Mount", "", "XPHB"],
	["VEH", "Vehicle (land)", "", "XPHB"], ["SHP", "Vehicle (water)", "", "XPHB"], ["AIR", "Vehicle (air)", "DMG", "XPHB"], ["SPC", "Vehicle (space)", "AAG", ""],
	["TG", "Trade good", "", "XDMG"], ["TB", "Trade bar", "XDMG", ""], ["$", "Treasure", "DMG", ""], ["$A", "Art object", "DMG", "XDMG"], ["$G", "Gemstone", "DMG", "XDMG"], ["$C", "Coins", "", "XPHB"], ["OTH", "Other", "", "XPHB"],
];
const uid = (code, source) => source ? `${code}|${source}` : code;
const WONDROUS = "wondrous";
const KIND_OPTIONS = [
	[WONDROUS, "Wondrous item"],
	["", "No type"],
	...KINDS.map(([code, name, source]) => [uid(code, source), name, "Types"]),
	...KINDS.filter(it => it[3]).map(([code, name,, source]) => [uid(code, source), `${name} (2024)`, "Types of the 2024 rules"]),
];
const PROPERTIES = [
	["2H", "Two-handed"], ["A", "Ammunition"], ["F", "Finesse"], ["H", "Heavy"], ["L", "Light"], ["LD", "Loading"], ["R", "Reach"], ["S", "Special"], ["T", "Thrown"], ["V", "Versatile"],
];
const PROPERTY_OPTIONS = [...PROPERTIES, ...PROPERTIES.filter(([code]) => code !== "S").map(([code, name]) => [`${code}|XPHB`, `${name} (2024)`])];
const MASTERIES = ["Cleave", "Graze", "Nick", "Push", "Sap", "Slow", "Topple", "Vex"].map(it => [`${it}|XPHB`, it]);
/** What weapons shoot, by the item that is one piece of it. */
const AMMUNITION = [
	...["Arrow", "Blowgun Needle", "Crossbow Bolt", "Sling Bullet"].map(it => [`${it}|phb`.toLowerCase(), it]),
	...["Energy Cell", "Modern Bullet", "Renaissance Bullet"].map(it => [it.toLowerCase(), it]),
	...["Arrow", "Bolt", "Firearm Bullet", "Needle", "Sling Bullet"].map(it => [`${it}|xphb`.toLowerCase(), `${it} (XPHB)`]),
];
const DAMAGE_CODES = {acid: "A", bludgeoning: "B", cold: "C", fire: "F", force: "O", lightning: "L", necrotic: "N", piercing: "P", poison: "I", psychic: "Y", radiant: "R", slashing: "S", thunder: "T"};

const RARITIES = [
	["none", "None (mundane)"], ["common", "Common"], ["uncommon", "Uncommon"], ["rare", "Rare"], ["very rare", "Very rare"], ["legendary", "Legendary"], ["artifact", "Artifact"],
	["varies", "Varies"], ["unknown", "Unknown"], ["unknown (magic)", "Unknown (magic)"],
];
const RECHARGES = [
	["dawn", "Dawn"], ["dusk", "Dusk"], ["midnight", "Midnight"], ["restShort", "A short rest"], ["restLong", "A long rest"], ["round", "Every round"],
	["week", "Every week"], ["month", "Every month"], ["year", "Every year"], ["special", "Special"],
];
const ATTUNERS = ["by a spellcaster", "by a bard", "by a cleric", "by a cleric or paladin", "by a druid", "by a druid or ranger", "by a paladin", "by a sorcerer", "by a warlock", "by a wizard", "by a sorcerer, warlock, or wizard"];

// ----- Fields -----

const kindOf = ({type, wondrous}) => type == null ? wondrous ? WONDROUS : "" : KIND_OPTIONS.find(([v]) => v === type || v.startsWith(`${type}|`))?.[0] ?? CUSTOM;
const kind = {
	...field("kind", "Type", choice(KIND_OPTIONS)),
	keys: ["type", "wondrous"],
	read: kindOf,
	write: (out, val, orig) => {
		if (val === kindOf(orig)) return;
		delete out.type;
		delete out.wondrous;
		if (val === WONDROUS) out.wondrous = true;
		else setKey(out, "type", val);
	},
};

const attunement = group("reqAttune", "Attunement", [
	part("how", "Attunement", choice([["", "Not needed"], ["yes", "Needed"], ["by", "Needed, only by some"], ["optional", "Optional"]])),
	part("who", "By whom", combo(same(ATTUNERS)), {isGrow: true, isShown: ({how}) => how === "by"}),
], {
	isWide: true,
	read: ({reqAttune: val}) => {
		if (!val) return {how: "", who: ""};
		if (val === true || val === "optional") return {how: val === true ? "yes" : val, who: ""};
		return typeof val === "string" ? {how: "by", who: val} : CUSTOM;
	},
	write: (out, {how, who}, orig) => {
		if (how === "by" && !who.trim()) throw new FormError("Attunement: say who can attune (e.g. \"by a wizard\"), or pick \"Needed\".");
		if (how) out.reqAttune = how === "yes" ? true : how === "by" ? who.trim() : how;
		else if (orig.reqAttune !== false) delete out.reqAttune;
	},
});

/** In gold pieces, stored in copper: a sling bullet is 0.2 copper. */
const value = field("value", "Value in gp", number, {
	read: ({value: val}) => val == null ? "" : typeof val === "number" ? String(val / 100) : CUSTOM,
	write: (out, val) => {
		const gold = parseNumber(val, "Value");
		setKey(out, "value", gold == null ? null : Number((gold * 100).toFixed(4)));
	},
});

const hasCharges = ({charges, recharge, rechargeAmount}) => [charges, recharge, rechargeAmount].some(it => it !== "");
/** A number, or a roll such as {@dice 1d6 + 1}. */
const rechargeAmount = field("rechargeAmount", "Charges regained", text, {
	hint: "{@dice 1d6 + 1}",
	isShown: hasCharges,
	read: ({rechargeAmount: val}) => val == null ? "" : ["number", "string"].includes(typeof val) ? String(val) : CUSTOM,
	write: (out, val, orig) => setKey(out, "rechargeAmount", /^\d+$/.test(val.trim()) && typeof orig.rechargeAmount !== "string" ? Number(val) : val.trim()),
});

const properties = field("property", "Properties", list(PROPERTY_OPTIONS, {mustPick: "Pick one from the list, or make your own with New, \"Item property\"."}), {
	isWide: true,
	describe: val => typeof val === "string" ? val.split("|")[0] : `${PROPERTY_OPTIONS.find(([v]) => v === val.uid)?.[1] ?? val.uid} (${val.note})`,
	/** Those of the custom books. */
	moreOptions: ownOptions("itemProperty", ({ent, source}) => `${ent.abbreviation}|${source}`),
});

const DAMAGE_OPTIONS = DAMAGE_TYPES.map(([it, label]) => [DAMAGE_CODES[it], label]);

/** Ammunition of the custom books goes by "Name (BOOK)", and any other text can be typed too. */
const ammunition = field("ammoType", "Ammunition", combo(AMMUNITION, {
	toText: val => {
		const [name, source] = typeof val === "string" && val === val.toLowerCase() ? val.split("|") : [];
		return name ? `${name[0].toUpperCase()}${name.slice(1)}${source ? ` (${source.toUpperCase()})` : ""}` : null;
	},
	fromText: txt => txt.replace(/\s*\(([a-z][\w-]+)\)$/i, "|$1").toLowerCase(),
}), {
	placeholder: "Pick or type: arrows, pellets...",
	moreOptions: database => database.getOwnRows().filter(({type, ent}) => ["item", "baseitem"].includes(type.prop) && isAmmunitionType(ent) && (ent.rarity ?? "none") === "none").map(({ent, source}) => [`${ent.name}|${source}`.toLowerCase(), `${ent.name} (${source})`]),
});
const isAmmunitionType = ({type}) => ["A", "AF"].includes(`${type ?? ""}`.split("|")[0]);

/** For a weapon that deals one of several types of damage, as the player likes. The first one is its `dmgType`, as in the books. */
const otherDamage = inRules(field("damageTypes", "Or, by choice of the player", list(DAMAGE_OPTIONS, {mustPick: "Pick one from the list."}), {
	symbols: "damage",
	placeholder: "Another type of damage",
	write: (out, val) => {
		if (val.some(it => !DAMAGE_OPTIONS.some(([code]) => code === it))) throw new FormError("Damage type: pick one from the list.");
		setKey(out, "damageTypes", val);
	},
}));

/** Kinds of armor next to light, medium and heavy. A new one is made by typing its name, and is then offered everywhere. */
const armorCategory = inRules(field("armorCategory", "Category", combo(ARMOR_CATEGORIES, {
	toText: val => typeof val === "string" && val === val.toLowerCase() ? val.replace(/^./, it => it.toUpperCase()) : null,
	fromText: txt => txt.toLowerCase(),
}), {
	placeholder: "Woven, Mail, Plated, or a new one",
	moreOptions: database => ownArmorCategories(database).filter(([it]) => !ARMOR_CATEGORIES.some(([known]) => known === it)),
}));
const toolCategory = inRules(field("toolCategory", "Kind of tool", choice([[null, "Not said"], ...TOOL_CATEGORIES.map(([it, label]) => [it, `${label} tool`])])));

const codeOf = values => String(values.kind === CUSTOM ? "" : values.kind).split("|")[0];

/** How much of a Dexterity modifier the site adds to an armor that doesn't say: null is all of it, and 0 nothing. */
const usualDexterity = ({type}) => {
	const [code] = (type ?? "").split("|");
	return code === "LA" ? null : code === "MA" ? 2 : 0;
};
const dexterityMax = choice([[0, "Not added"], [null, "Added"], ...[1, 2, 3, 4, 5].map(it => [it, `Added, up to +${it}`])]);
/** New light armor only gets the bonus if the writer wants it to. */
const dexterity = field("dexterityMax", "Dexterity modifier", dexterityMax, {
	isShown: values => codeOf(values) !== "S",
	follows: {id: "kind", get: values => codeOf(values) === "MA" ? 2 : 0},
	read: ent => dexterityMax.read(ent.dexterityMax === undefined ? usualDexterity(ent) : ent.dexterityMax),
	write: (out, val, orig) => {
		const isOwn = "dexterityMax" in orig && orig.type === out.type;
		if (val === usualDexterity(out) && !isOwn) delete out.dexterityMax;
		else out.dexterityMax = val;
	},
});

// ----- What to show -----

const isAmmunition = values => ["A", "AF"].includes(codeOf(values));
const isFilled = val => val === CUSTOM || (Array.isArray(val) ? val.length > 0 : !!val);
const hasAny = (values, ids) => ids.some(id => isFilled(values[id]));
const isWeapon = values => ["M", "R"].includes(codeOf(values)) || hasAny(values, ["weaponCategory", "dmg1", "dmgType", "dmg2", "property", "mastery"]);
const isArmor = values => ["LA", "MA", "HA", "S"].includes(codeOf(values)) || hasAny(values, ["ac", "strength", "stealth", "armorCategory"]);
const isToolForm = values => ["T", "AT", "INS", "GS"].includes(codeOf(values)) || isFilled(values.toolCategory);
/** Those that need it, also when the property is one of the custom books. */
const usesAmmunition = values => isWeapon(values) && (codeOf(values) === "R" || isFilled(values.ammoType) || isFilled(values.range));

const bonus = (id, label, opts) => field(id, label, combo(same(BONUSES)), {placeholder: "+0", ...opts});

const sections = [
	section("Basics", [
		nameField,
		kind,
		field("rarity", "Rarity", combo(RARITIES, {isStrict: true}), {symbols: "rarity"}),
		attunement,
		value,
		field("weight", "Weight", number, {widget: "weight"}),
		field("charges", "Charges", integer),
		field("recharge", "Regains charges at", combo(RECHARGES, {isStrict: true}), {isShown: hasCharges}),
		rechargeAmount,
	]),
	section("Weapon", [
		field("weaponCategory", "Category", choice([[null, "None"], ["simple", "Simple"], ["martial", "Martial"]]), {isShown: isWeapon}),
		field("dmg1", "Damage", combo(same(DICE)), {isShown: isWeapon}),
		field("dmgType", "Damage type", combo(DAMAGE_OPTIONS, {isStrict: true}), {symbols: "damage", isShown: isWeapon}),
		{...otherDamage, isShown: values => isWeapon(values) && isFilled(values.dmgType)},
		field("dmg2", "Damage with two hands", combo(same(DICE)), {placeholder: "If versatile", isShown: isWeapon}),
		field("range", "Range", text, {hint: "80/320", placeholder: "If ranged or thrown: 80/320", isShown: isWeapon}),
		{...ammunition, isShown: usesAmmunition},
		bonus("bonusWeapon", "Bonus to attack and damage"),
		{...properties, isShown: isWeapon},
		field("mastery", "Mastery (2024 rules)", list(MASTERIES, {mustPick: "Pick one from the list."}), {isWide: true, isShown: isWeapon, describe: val => typeof val === "string" ? val.split("|")[0] : `${val.uid.split("|")[0]} (${val.note})`}),
	], {isShown: values => isWeapon(values) || isAmmunition(values) || isFilled(values.bonusWeapon)}),
	section("Armor", [
		field("ac", "Armor Class", integer),
		armorCategory,
		dexterity,
		field("strength", "Strength needed", text),
		flag("stealth", "Disadvantage on Stealth"),
	], {isShown: isArmor}),
	section("Tool", [toolCategory], {isShown: isToolForm, hint: "Races, classes, feats and backgrounds can give a tool of choice of one kind."}),
	section("Description", [description("", {isWide: true})]),
	section("Bonuses and effects", [
		bonus("bonusAc", "Bonus to AC"),
		bonus("bonusSavingThrow", "Bonus to saving throws"),
		bonus("bonusSpellAttack", "Bonus to spell attacks"),
		bonus("bonusSpellSaveDc", "Bonus to spell save DC"),
		damageList("resist", "Gives resistance to"),
		damageList("immune", "Gives immunity to"),
		conditionList("conditionImmune", "Gives immunity to conditions"),
		flag("curse", "Cursed"),
		flag("sentient", "Sentient"),
	], {isFolded: true, hint: "Shown with the item, and used by the site's search filters."}),
	effectsSection({hint: "What else the character app should work out while the item is worn or held. A value is a number, or a formula with level, prof (proficiency bonus) and str, dex, con, int, wis, cha."}),
	loreSection,
];

const rarityOf = ent => ent.rarity && ent.rarity !== "none" ? ent.rarity : "";

/** Items refer to the custom properties by their abbreviation and book, and to ammunition by its name and book. */
const pointers = ent => {
	const [ammunition, book] = typeof ent.ammoType === "string" ? ent.ammoType.split("|") : [];
	return [
		...(Array.isArray(ent.property) ? ent.property : []).flatMap((it, i) => {
			const [name, source] = typeof it === "string" ? it.split("|") : [];
			return source ? [{prop: "itemProperty", name, source, move: (...to) => { ent.property[i] = to.join("|"); }}] : [];
		}),
		...(book ? ["item", "baseitem"].map(prop => ({prop, name: ammunition, source: book, move: (...to) => { ent.ammoType = to.join("|").toLowerCase(); }})) : []),
	];
};

export const item = makeType({
	prop: "item",
	label: "Item",
	plural: "Items",
	files: ["data/items.json"],
	sections: [
		...sections.slice(0, -1),
		section("Stronger versions", [], {layout: "versions", hint: "Adds a copy of its own to the book, with its bonus, rarity and text raised to match."}),
		sections.at(-1),
	],
	template: {rarity: "common", wondrous: true, entries: ["Describe what the item does."]},
	info: rarityOf,
	// These also go for the types listed with it: templates have the key "inherits"
	filters: [
		filter("Rarity", ({inherits, ...ent}) => inherits?.rarity ?? ent.rarity ?? "none", RARITIES),
		filter("Type", ({type, wondrous}) => type ? type.split("|")[0] : wondrous ? WONDROUS : "", [[WONDROUS, "Wondrous item"], ...KINDS, ["GV", "Template"], ["", "No type"]]),
		filter("Attunement", ({inherits, ...ent}) => (inherits ?? ent).reqAttune ? "Needed" : "Not needed"),
	],
	isLike: ent => ["rarity", "wondrous", "reqAttune", "weaponCategory"].some(k => k in ent),
	pointers,
	versions,
});

/** Such as "Flame Tongue": the site makes an item from it for each mundane one that fits. What those get is under "inherits". */
export const itemTemplate = makeType({
	prop: "magicvariant",
	label: "Item template",
	plural: "Item templates",
	listedUnder: "item",
	files: ["data/magicvariants.json"],
	fluffProp: "item",
	canLink: false,
	info: ent => ["template", rarityOf(ent.inherits ?? {})].filter(Boolean).join(", "),
	isLike: ent => !!(ent.inherits && ent.requires),
	getSource: ent => ent.source ?? ent.inherits?.source,
	toOwn: (ent, source) => ({...toOwn(ent, source), inherits: toOwn(ent.inherits ?? {}, source)}),
	pGetPreview: async ({inherits, ...ent}) => ({...inherits, ...ent, entries: ent.entries ?? inherits?.entries}),
});

/** Weapons, armor and gear without magic. The site makes its "+1 Longsword" and the like from them. */
export const baseItem = makeType({
	prop: "baseitem",
	label: "Mundane item",
	plural: "Mundane items",
	listedUnder: "item",
	files: ["data/items-base.json"],
	fluffProp: "item",
	sections,
	template: {type: "M", rarity: "none", weaponCategory: "simple", weapon: true, dmg1: "1d6", dmgType: "S"},
	info: () => "mundane",
	pointers,
});

export const itemGroup = makeType({
	prop: "itemGroup",
	label: "Item group",
	plural: "Item groups",
	listedUnder: "item",
	files: ["data/items.json"],
	fluffProp: "item",
	sections: [
		sections[0],
		section("Items in the group", [field("items", "", list(), {
			isWide: true,
			placeholder: "Pick them below",
			describe: uid => uid.replace(/\|(.*)$/, " ($1)"),
			browse: {label: "Pick items...", title: "Add items to the group", types: ["item", "baseitem"], toValue: ({ent, source}) => `${ent.name}|${source}`},
		})]),
		...sections.slice(1),
	],
	template: {rarity: "varies", wondrous: true, entries: ["Describe the group."]},
	info: ent => ["group", rarityOf(ent)].filter(Boolean).join(", "),
});

// ----- Properties of your own, such as Finesse or Versatile -----

/** The usual shape is one block with the property's name and its text in it. */
const getBlock = ({entries}) => Array.isArray(entries) && entries.length === 1 && entries[0]?.type === "entries" && hasOnly(entries[0], ["type", "name", "entries"]) ? entries[0] : null;
const nameOf = ent => ent.name ?? getBlock(ent)?.name ?? "";
const propertyText = description("Description", {hint: "Shown when you hover over the property on an item."});

export const itemProperty = makeType({
	prop: "itemProperty",
	label: "Item property",
	plural: "Item properties",
	canLink: false,
	idKey: "abbreviation",
	uniqueKeys: {name: "name", abbreviation: "abbreviation"},
	sections: [
		section("Basics", [
			{
				...nameField,
				read: nameOf,
				write: (out, val, orig) => {
					if (val === nameOf(orig)) return;
					const block = getBlock(out);
					nameField.write(out, val, orig);
					if (block) out.entries = [{...block, name: out.name}];
				},
			},
			field("abbreviation", "Abbreviation", text, {
				hint: "SV for Silvered",
				write: (out, val) => {
					if (!val.trim() || /[|,]/.test(val)) throw new FormError("The abbreviation is required, and can't contain | or a comma.");
					out.abbreviation = val.trim();
				},
			}),
		], {hint: "Give the property to a weapon under its \"Properties\". The abbreviation is how items refer to it."}),
		section("Description", [{
			...propertyText,
			label: "",
			isWide: true,
			read: ent => propertyText.read({entries: getBlock(ent)?.entries ?? ent.entries}),
			write: (out, val, orig) => {
				if (!getBlock(orig) && orig.entries) { propertyText.write(out, val); return; }
				const text = {};
				propertyText.write(text, val);
				setKey(out, "entries", text.entries && [{type: "entries", name: out.name ?? nameOf(orig), entries: text.entries}]);
			},
		}]),
	],
	template: {name: "New property", abbreviation: "NP", entries: [{type: "entries", name: "New property", entries: ["Describe what the property does."]}]},
	canHide: false, // the site has no page for them
	isLike: ent => !!(ent.abbreviation && ent.entries),
	displayName: ent => nameOf(ent) || ent.abbreviation || "(unnamed)",
	info: ent => ent.abbreviation ?? "",
});
