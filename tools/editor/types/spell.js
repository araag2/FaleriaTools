import {CONDITIONS, DAMAGE_TYPES, titled} from "./options.js";
import {CUSTOM, FormError, choice, clone, combo, field, group, hasOnly, integer, isObject, isSame, list, number, parseNumber, part, setKey, text} from "../fields.js";
import {description, filter, loreSection, makeType, nameField, section} from "./base.js";
import {entriesToText, textToEntries} from "../../shared/text.js";

const CLASS_LISTS = "data/generated/gendata-spell-source-lookup.json";

/** An official spell's class lists. The site keeps them in one generated file, by class and by subclass. */
function getClasses ({class: lists, classVariant: variants, subclass: subclasses}) {
	const out = {};
	for (const [key, bySource] of [["fromClassList", lists], ["fromClassListVariant", variants]]) {
		for (const [source, byName] of Object.entries(bySource ?? {})) {
			for (const [name, info] of Object.entries(byName)) {
				const definedIn = info.definedInSource ? [info.definedInSource] : info.definedInSources ?? (info === true ? [null] : []);
				for (const definedInSource of definedIn) (out[key] ??= []).push({name, source, ...(definedInSource ? {definedInSource} : {})});
			}
		}
	}
	for (const [classSource, byClass] of Object.entries(subclasses ?? {})) {
		for (const [className, bySource] of Object.entries(byClass)) {
			for (const [source, byShortName] of Object.entries(bySource)) {
				for (const [shortName, {name = shortName, subSubclasses = [null]}] of Object.entries(byShortName)) {
					for (const subSubclass of subSubclasses) (out.fromSubclass ??= []).push({class: {name: className, source: classSource}, subclass: {name, shortName, source, ...(subSubclass ? {subSubclass} : {})}});
				}
			}
		}
	}
	return out;
}

// ----- Casting -----

const SCHOOLS = [["A", "Abjuration"], ["C", "Conjuration"], ["D", "Divination"], ["E", "Enchantment"], ["V", "Evocation"], ["I", "Illusion"], ["N", "Necromancy"], ["T", "Transmutation"]];
const LEVELS = [[0, "Cantrip"], ...Array.from({length: 9}, (_, i) => [i + 1, `Level ${i + 1}`])];
const levelOf = ({level}) => LEVELS.find(([it]) => it === level)?.[1] ?? "";

const only = (val, keys) => Array.isArray(val) && val.length === 1 && isObject(val[0]) && hasOnly(val[0], keys) ? val[0] : null;

const time = group("time", "Casting time", [
	part("number", "Casting time", integer, {isShort: true}),
	part("unit", "Unit", choice([["action", "Action"], ["bonus", "Bonus action"], ["reaction", "Reaction"], ["minute", "Minutes"], ["hour", "Hours"]])),
	part("condition", "When", text, {placeholder: "which you take when...", isGrow: true, isShown: ({unit, condition}) => ["reaction", "bonus"].includes(unit) || !!condition}),
], {
	isWide: true,
	read: ({time: val}) => {
		const it = only(val, ["number", "unit", "condition"]);
		return it && Number.isInteger(it.number) && ["action", "bonus", "reaction", "minute", "hour"].includes(it.unit) ? {number: String(it.number), unit: it.unit, condition: it.condition ?? ""} : CUSTOM;
	},
	write: (out, {number, unit, condition}) => {
		out.time = [{number: parseNumber(number, "Casting time", {isInteger: true, isRequired: true}), unit, ...(condition.trim() ? {condition: condition.trim()} : {})}];
	},
});

const PLACES = ["self", "touch", "sight", "unlimited"];
const DISTANCES = ["feet", "miles"];
const AREAS = ["radius", "sphere", "cone", "line", "cube", "hemisphere", "emanation"];
const isMeasured = ({kind}) => !PLACES.includes(kind) && kind !== "special";
const range = group("range", "Range", [
	part("kind", "Range", choice([...titled([...PLACES, ...DISTANCES]), ["special", "Special"], ...AREAS.map(it => [it, `Self (${it})`])])),
	part("amount", "Distance", integer, {isShort: true, isShown: isMeasured}),
], {
	read: ({range: val}) => {
		const {type, distance = {}} = val ?? {};
		if (!val || !hasOnly(val, ["type", "distance"])) return CUSTOM;
		if (type === "special" && !val.distance) return {kind: "special", amount: ""};
		if (type === "point" && PLACES.includes(distance.type) && hasOnly(distance, ["type"])) return {kind: distance.type, amount: ""};
		const kind = type === "point" && DISTANCES.includes(distance.type) ? distance.type : AREAS.includes(type) && distance.type === "feet" ? type : null;
		return kind && Number.isInteger(distance.amount) && hasOnly(distance, ["type", "amount"]) ? {kind, amount: String(distance.amount)} : CUSTOM;
	},
	write: (out, val) => {
		const {kind} = val;
		if (kind === "special") out.range = {type: "special"};
		else if (!isMeasured(val)) out.range = {type: "point", distance: {type: kind}};
		else {
			const amount = parseNumber(val.amount, "Range", {isInteger: true, isRequired: true});
			out.range = AREAS.includes(kind) ? {type: kind, distance: {type: "feet", amount}} : {type: "point", distance: {type: kind, amount}};
		}
	},
});

const TIMED = ["round", "minute", "hour", "day", "week", "year"];
const ENDS = {dispelled: ["dispel"], triggered: ["dispel", "trigger"]};
const isTimed = ({kind}) => TIMED.includes(kind);
const duration = group("duration", "Duration", [
	part("kind", "Duration", choice([["instant", "Instantaneous"], ...TIMED.map(it => [it, `${it[0].toUpperCase()}${it.slice(1)}s`]), ["dispelled", "Until dispelled"], ["triggered", "Until dispelled or triggered"], ["special", "Special"]])),
	part("amount", "How many", integer, {isShort: true, isShown: isTimed}),
	{id: "concentration", label: "Concentration", widget: "check", blank: false, isShown: isTimed},
], {
	read: ({duration: val}) => {
		const it = only(val, ["type", "duration", "concentration", "ends"]);
		if (!it) return CUSTOM;
		const out = {kind: it.type, amount: "1", concentration: false};
		if (["instant", "special"].includes(it.type) && hasOnly(it, ["type"])) return out;
		if (it.type === "permanent") {
			const kind = Object.keys(ENDS).find(k => isSame(ENDS[k], it.ends));
			return kind ? {...out, kind} : CUSTOM;
		}
		const isSimple = it.type === "timed" && !it.ends && (it.concentration ?? true) === true && TIMED.includes(it.duration?.type) && hasOnly(it.duration, ["type", "amount"]) && Number.isInteger(it.duration.amount);
		return isSimple ? {kind: it.duration.type, amount: String(it.duration.amount), concentration: !!it.concentration} : CUSTOM;
	},
	write: (out, val) => {
		const {kind} = val;
		if (ENDS[kind]) out.duration = [{type: "permanent", ends: [...ENDS[kind]]}];
		else if (!isTimed(val)) out.duration = [{type: kind}];
		else out.duration = [{type: "timed", duration: {type: kind, amount: parseNumber(val.amount, "Duration", {isInteger: true, isRequired: true})}, ...(val.concentration ? {concentration: true} : {})}];
	},
});

const hasMaterial = ({m}) => m;
const components = group("components", "Components", [
	{id: "v", label: "Verbal", widget: "check", blank: false},
	{id: "s", label: "Somatic", widget: "check", blank: false},
	{id: "m", label: "Material", widget: "check", blank: false},
	part("text", "Material", text, {placeholder: "a bit of fleece", isWide: true, isShown: hasMaterial}),
	part("cost", "Cost in gp", number, {placeholder: "If it has one", isShown: hasMaterial}),
	part("consume", "Used up by the spell", choice([[null, "No"], [true, "Yes"], ["optional", "Optionally"]]), {isShown: hasMaterial}),
], {
	isWide: true,
	isLabelled: true,
	read: ({components: val = {}}) => {
		if (!isObject(val)) return CUSTOM;
		const {v, s, m = false} = val;
		const {text = "", cost = null, consume = null, ...rest} = isObject(m) ? m : {text: typeof m === "string" ? m : ""};
		const isSimple = !Object.keys(rest).length && typeof text === "string" && (cost === null || typeof cost === "number") && [null, true, "optional"].includes(consume);
		return isSimple ? {v: !!v, s: !!s, m: m !== false, text, cost: cost === null ? "" : String(cost / 100), consume} : CUSTOM;
	},
	write: (out, val, {components: orig}) => {
		const {v, s, m, ...rest} = orig ?? {};
		if (val.v) rest.v = v || true;
		if (val.s) rest.s = s || true;
		if (val.m) {
			const [txt, cost] = [val.text.trim(), parseNumber(val.cost, "Cost of the material")];
			const isPlain = cost == null && !val.consume && !isObject(m);
			if ((cost != null || val.consume) && !txt) throw new FormError("Components: a material with a cost needs a description.");
			rest.m = isPlain ? txt || true : {text: txt, ...(cost == null ? {} : {cost: Math.round(cost * 100)}), ...(val.consume ? {consume: val.consume} : {})};
		}
		setKey(out, "components", rest);
	},
});

// ----- At higher levels: one block, whose name depends on the rules -----

const higher = {
	...field("entriesHigherLevel", "At higher levels", {widget: "entries", blank: ""}),
	isWide: true,
	read: ({entriesHigherLevel: val}) => {
		if (val == null) return "";
		const it = only(val, ["type", "name", "entries"]);
		return (it?.type === "entries" && it.name && entriesToText(it.entries)) || CUSTOM;
	},
	write: (out, val, {entriesHigherLevel: orig}) => {
		const entries = textToEntries(val);
		setKey(out, "entriesHigherLevel", entries.length ? [{type: "entries", name: orig?.[0]?.name ?? (out.level === 0 ? "Cantrip Upgrade" : "At Higher Levels"), entries}] : null);
	},
};

// ----- Who can cast it -----

const CLASSES = [
	...["Artificer|TCE", "Bard|PHB", "Cleric|PHB", "Druid|PHB", "Paladin|PHB", "Ranger|PHB", "Sorcerer|PHB", "Warlock|PHB", "Wizard|PHB"],
	...["Artificer|EFA", "Bard|XPHB", "Cleric|XPHB", "Druid|XPHB", "Paladin|XPHB", "Ranger|XPHB", "Sorcerer|XPHB", "Warlock|XPHB", "Wizard|XPHB"],
].map((it, i) => {
	const [name, source] = it.split("|");
	return [{name, source}, i < 9 ? name : `${name} (2024)`];
});

const classes = field("classes", "Classes", list(CLASSES), {
	isWide: true,
	describe: ({name, source}) => `${name} (${source})`,
	/** Those of the custom books. */
	moreOptions: database => database.getOwnRows().filter(it => it.type.prop === "class").map(({ent, source}) => [{name: ent.name, source}, `${ent.name} (${source})`]),
	read: ({classes: val}) => {
		if (val == null) return [];
		return isObject(val) && (val.fromClassList ?? []).every(isObject) ? clone(val.fromClassList ?? []) : CUSTOM;
	},
	write: (out, val) => {
		const all = {...out.classes};
		setKey(all, "fromClassList", val.map(it => {
			if (typeof it === "string") throw new FormError(`Classes: there is no "${it}". Pick one from the list.`);
			return clone(it);
		}));
		setKey(out, "classes", all);
	},
});

const SAVES = titled(["strength", "dexterity", "constitution", "intelligence", "wisdom", "charisma"]);

export const spell = makeType({
	prop: "spell",
	label: "Spell",
	plural: "Spells",
	index: "data/spells/index.json",
	sections: [
		section("Basics", [
			nameField,
			field("level", "Level", choice(LEVELS)),
			field("school", "School", combo(SCHOOLS, {isStrict: true}), {symbols: "school"}),
			classes,
		]),
		section("Casting", [
			time,
			range,
			duration,
			components,
			{
				id: "ritual",
				label: "Can be cast as a ritual",
				widget: "check",
				blank: false,
				keys: ["meta"],
				read: ({meta}) => !!meta?.ritual,
				write: (out, val) => {
					const {ritual, ...meta} = out.meta ?? {};
					setKey(out, "meta", val ? {...meta, ritual: ritual || true} : meta);
				},
			},
		]),
		section("Description", [description("", {isWide: true}), {...higher, isWide: true}]),
		section("Search filters", [
			field("damageInflict", "Damage it deals", list(DAMAGE_TYPES), {symbols: "damage", isWide: true}),
			field("conditionInflict", "Conditions it causes", list(CONDITIONS), {symbols: "condition", isWide: true}),
			field("savingThrow", "Saving throws", list(SAVES), {symbols: "ability", isWide: true}),
		], {isFolded: true, hint: "What the filters on the Spells page find it by."}),
		loreSection,
	],
	template: {
		level: 1,
		school: "V",
		time: [{number: 1, unit: "action"}],
		range: {type: "point", distance: {type: "feet", amount: 60}},
		components: {v: true, s: true},
		duration: [{type: "instant"}],
		entries: ["Describe what the spell does."],
	},
	info: levelOf,
	filters: [
		filter("Level", ent => ent.level, LEVELS),
		filter("School", ent => ent.school, SCHOOLS),
		filter("Class", (ent, lists) => ent.classes ? (ent.classes.fromClassList ?? []).map(it => it.name) : Object.values(lists[ent.source?.toLowerCase()]?.[ent.name?.toLowerCase()]?.class ?? {}).flatMap(Object.keys), [], {path: CLASS_LISTS}),
	],
	isLike: ent => "school" in ent && "level" in ent,
	pointers: ent => (ent.classes?.fromClassList ?? []).map(it => ({prop: "class", name: it.name, source: it.source, move: (name, source) => Object.assign(it, {name, source})})),
	pComplete: async (ent, pRead) => {
		const lists = (await pRead(CLASS_LISTS))[ent.source.toLowerCase()]?.[ent.name.toLowerCase()];
		if (lists && !ent.classes) ent.classes = getClasses(lists);
	},
});
