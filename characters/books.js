/**
 * Everything a character can be made of: the official content and the custom books, as the website loads them.
 * Only this file and texts.js use the site's own code. A `ref` names an entry: "Fighter|PHB", in any case.
 */
import {CONDITIONS} from "./model/rules.js";
import {subclassRef} from "./model/character.js";
import {isKind, isTool} from "./model/item-kinds.js";

const {BrewUtil2, DataUtil, ExcludeUtil, Renderer, SourceUtil, UrlUtil} = globalThis;

/** The official entries of a kind, and those of the custom books. */
async function pLoadProp (prop, util = DataUtil[prop]) {
	const all = await Promise.all([util.loadJSON(), util.loadBrew ? util.loadBrew() : BrewUtil2.pGetBrewProcessed()]);
	return all.flatMap(it => it[prop] ?? []);
}

const LOADERS = {
	class: async () => (await pLoadProp("class")).filter(it => !it.isSidekick && !/sidekick/i.test(it.name)),
	subclass: () => pLoadProp("subclass", DataUtil.class),
	race: () => pLoadProp("race"),
	background: () => pLoadProp("background"),
	feat: () => pLoadProp("feat"),
	optionalfeature: () => pLoadProp("optionalfeature"),
	aspiration: async () => (await pLoadProp("charoption")).filter(it => [it.optionType].flat().includes("Aspiration")),
	language: () => pLoadProp("language"),
	action: async () => (await DataUtil.loadJSON("data/actions.json")).action,
	legendaryGroup: () => pLoadProp("legendaryGroup"),
	spell: async () => {
		const brew = await BrewUtil2.pGetBrewProcessed();
		Renderer.spell.populateBrewLookup(brew);
		return [...await DataUtil.spell.pLoadAll(), ...brew.spell ?? []];
	},
	// Of the groups, those without magic are things to carry themselves, such as a holy symbol of any shape
	item: async () => {
		const all = (await pLoadProp("item")).filter(it => !it._isItemGroup || it.rarity === "none");
		// Longswords and the like are marked by the site, but the kinds of weapons and tools that a custom book adds aren't
		for (const it of all) it._isKind = it._isBaseItem || (BrewUtil2.hasSourceJson(it.source) && isKind(it));
		return all;
	},
	sense: async () => (await BrewUtil2.pGetBrewProcessed()).sense ?? [], // the official ones are in rules.js
	condition: async () => (await BrewUtil2.pGetBrewProcessed()).condition ?? [], // the official ones are in rules.js
};
/** What most of the app needs. Spells and items are larger, and load when they are first needed. */
const BASICS = ["class", "subclass", "race", "background", "feat", "optionalfeature", "aspiration", "language", "action", "condition", "sense"];

/** The books that spells mean when they name a creature or a kind of them, for the older and the newer ones. */
const MANUALS = {classic: "MM", modern: "XMM"};
export const manualFor = source => MANUALS[SourceUtil.isClassicSource(source) ? "classic" : "modern"];

const lower = txt => `${txt ?? ""}`.toLowerCase();
const byName = (a, b) => a.name.localeCompare(b.name) || a.source.localeCompare(b.source);
const subclassKey = (cls, ref) => lower(`${cls}/${ref}`);

export class Books {
	#lists = {};
	#sorted = {};
	#visible = {};
	#lookups = {};
	#loading = {};

	/** Load the basics, or the given kinds. Loading something twice does nothing. */
	async pLoad (...kinds) {
		if (!kinds.length) kinds = BASICS;
		await BrewUtil2.pInit();
		// Classes come before the site knows what is hidden, as it then leaves out the features of a hidden class
		await Promise.all(kinds.map(kind => this.#loading[kind] ??= this.#pLoadKind(kind)));
		await ExcludeUtil.pInitialise();
		this.#dropHiddenFeatures(kinds);
		return this;
	}

	/** Hidden features are gone, except those of a hidden class, as a character may have it from before: it only loses what books add that are switched off completely. */
	#dropHiddenFeatures (kinds) {
		for (const kind of ["class", "subclass"].filter(it => kinds.includes(it))) {
			for (const ent of this.#lists[kind]) {
				const isEntHidden = this.#isHidden(kind, ent);
				const isKept = it => isEntHidden && (it.source === ent.source || !this.#isBookHidden(it.source, `${kind}Feature`));
				const isGone = it => it.name && it.source && !isKept(it) && this.#isHidden(`${kind}Feature`, it);
				ent[`${kind}Features`] = ent[`${kind}Features`]?.map(level => Array.isArray(level) ? level.filter(it => !isGone(it)) : level);
			}
		}
	}

	async #pLoadKind (kind) { this.#lists[kind] = await LOADERS[kind](); }

	isLoaded (kind) { return !!this.#lists[kind]; }

	/** What players can choose from: everything the website shows, by name. `isWithHidden` adds what is switched off there. */
	list (kind, {isWithHidden = false} = {}) {
		if (!this.#lists[kind]) return []; // not loaded yet
		const cache = isWithHidden ? this.#sorted : this.#visible;
		return cache[kind] ??= isWithHidden
			? [...this.#lists[kind]].sort(byName)
			: this.list(kind, {isWithHidden: true}).filter(it => !this.#isHidden(kind, it));
	}

	#isHidden (kind, ent) {
		const prop = ent.__prop ?? kind;
		const toHash = UrlUtil.URL_TO_HASH_BUILDER[prop] ?? UrlUtil.URL_TO_HASH_GENERIC;
		return ExcludeUtil.isExcluded(toHash(ent), prop, ent.source);
	}

	/** An entry, also if it is hidden now: a character may have it from before. Null if there is none. */
	get (kind, ref) {
		if (!ref) return null;
		const lookup = this.#lookups[kind] ??= this.#lists[kind] && this.#makeLookup(kind);
		if (!lookup) return null;
		const [name, source] = lower(ref).split("#")[0].split("|");
		return lookup.get(`${name}|${source || "phb"}`) ?? (source ? null : lookup.get(`${name}|xphb`)) ?? null;
	}

	/** A condition of the custom books by its name, or undefined. */
	ownCondition (name) { return this.list("condition", {isWithHidden: true}).find(it => lower(it.name) === lower(name)); }

	/** The names of all conditions without levels, the official ones first. */
	conditions () { return [...new Set([...CONDITIONS, ...this.list("condition").map(it => lower(it.name))])]; }

	/** Senses that the custom books add. */
	ownSenses () { return this.list("sense").map(it => lower(it.name)); }

	/** The kinds of weapons there are, such as longswords, with those of the custom books. */
	weaponKinds () { return this.list("item").filter(it => it._isKind && it.weaponCategory); }

	/** The tools that the custom books add. */
	ownTools () { return this.list("item").filter(it => it._isKind && isTool(it)); }

	#makeLookup (kind) {
		return new Map(this.#lists[kind].flatMap(it => [it.name, ...(it.alias ?? [])].map(name => [lower(`${name}|${it.source}`), it])).reverse());
	}

	/* ----- Creatures: there are many, so each book is loaded when it is needed ----- */

	#creatures = {};
	#isBookUsual (source) { return Object.values(MANUALS).includes(source) || !this.#isBookHidden(source); }
	/** The official books with creatures that the website shows, and the manuals. */
	#usualBooks = files => files.filter(it => this.#isBookUsual(it));
	/** The files that are only loaded once they are needed, to have them on the device: creatures, the icons, and what texts often link to. */
	async pListLaterFiles () {
		const index = await DataUtil.monster.pLoadIndex();
		return [
			...this.#usualBooks(Object.keys(index)).map(it => `data/bestiary/${index[it]}`),
			...["bestiary/legendarygroups", "bestiary/template", "conditionsdiseases", "skills", "senses", "generated/bookref-quick"].map(it => `data/${it}.json`),
			"fonts/fontawesome/fa-solid-900.woff2",
			"fonts/Convergence-Regular.woff2",
			"lib/peerjs.js",
			"characters/encounters.webmanifest",
		];
	}

	/** Load the creatures of some books, or without any, of all that the website shows and of the manuals. With `isAll`, of every book there is. */
	async pLoadCreatures (sources = null, {isAll = false} = {}) {
		const files = Object.keys(await DataUtil.monster.pLoadIndex());
		const own = (await BrewUtil2.pGetBrewProcessed()).monster ?? [];
		const wanted = sources?.map(lower) ?? [...isAll ? files : this.#usualBooks(files), ...own.map(it => it.source)].map(lower);
		await Promise.all([...new Set(wanted)].map(source => this.#loading[`monster/${source}`] ??= (async () => {
			const file = files.find(it => lower(it) === source);
			const all = file ? (await DataUtil.monster.pLoadSingleSource(file)).monster : own.filter(it => lower(it.source) === source);
			// Of what a spell brings, each form is a creature of its own
			const list = all.flatMap(it => {
				const forms = it.summonedBySpell ? DataUtil.monster.getVersions(it) : [];
				return forms.length ? forms : [it];
			});
			this.#creatures = {...this.#creatures, [source]: list};
			this.#allCreatures = null;
		})().catch(e => {
			delete this.#loading[`monster/${source}`]; // so that it can be tried again
			throw e;
		})));
	}

	#allCreatures = null;
	/** Those that are loaded, by name. Without `isWithHidden`, those of books that are switched off on the site are left out. */
	creatures ({isWithHidden = false} = {}) {
		const all = this.#allCreatures ??= Object.values(this.#creatures).flat().sort(byName);
		return isWithHidden ? all : all.filter(it => !this.#isBookHidden(it.source));
	}

	/** Whether a creature is of a book that the site shows, or of a manual. */
	isUsual ({source}) { return this.#isBookUsual(source); }

	/** A creature of a book that is loaded: "Goblin|MM". Null if there is none. */
	creature (ref) {
		const [name, source] = lower(ref).split("|");
		return this.#creatures[source]?.find(it => lower(it.name) === name) ?? null;
	}

	/** What a creature shares with others of its kind, such as lair actions. Null if there is nothing. */
	groupOf ({legendaryGroup: group}) { return group ? this.get("legendaryGroup", `${group.name}|${group.source}`) : null; }

	/** The forms of a creature, by the name that a text has for it: "bestial spirit|tce" */
	creaturesNamed (ref) {
		const [name, source] = lower(ref).split("|");
		return (this.#creatures[source] ?? []).filter(it => lower(it.name) === name || lower(it._versionBase_name) === name);
	}

	/** As strong as the spell or the class that brings it makes it. */
	async pScaleCreature (ent, {spellLevel = 0, classLevel = 1} = {}) {
		const {ScaleClassSummonedCreature, ScaleSpellSummonedCreature} = globalThis;
		if (ent.summonedBySpellLevel != null) return ScaleSpellSummonedCreature.scale(ent, Math.max(spellLevel, ent.summonedBySpellLevel));
		if (ent.summonedByClass || ent.summonedScaleByPlayerLevel) return ScaleClassSummonedCreature.scale(ent, Math.max(classLevel, 1));
		return ent;
	}

	#isBookHidden (source, prop = "monster") { return ExcludeUtil.isExcluded("", prop, source); }

	#subclassesByClass = null;
	/** The subclasses of a class that players can choose from. */
	subclasses (classRef) { return this.list("subclass").filter(it => lower(`${it.className}|${it.classSource}`) === lower(classRef)); }

	subclass (classRef, ref) {
		this.#subclassesByClass ??= new Map(this.#lists.subclass.map(it => [subclassKey(`${it.className}|${it.classSource}`, subclassRef(it)), it]));
		return this.#subclassesByClass.get(subclassKey(classRef, ref)) ?? null;
	}

	#classesOf = new Map();
	/** The names of the classes that have a spell in their list, of either edition: a table may use the spells of one with the classes of the other. */
	classesOf (spell) {
		if (!this.#classesOf.has(spell)) {
			const all = ["classes", "_tmpClasses"].flatMap(key => ["fromClassList", "fromClassListVariant"].flatMap(list => spell[key]?.[list] ?? []));
			this.#classesOf.set(spell, new Set(all.map(it => lower(it.name))));
		}
		return this.#classesOf.get(spell);
	}
}
