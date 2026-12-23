/**
 * Everything a character can be made of: the official content and the custom books, as the website loads them.
 * Only this file and texts.js use the site's own code. A `ref` names an entry: "Fighter|PHB", in any case.
 */
import {subclassRef} from "./model/character.js";

const {BrewUtil2, DataUtil, ExcludeUtil, Renderer, UrlUtil} = globalThis;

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
	spell: async () => {
		const brew = await BrewUtil2.pGetBrewProcessed();
		Renderer.spell.populateBrewLookup(brew);
		return [...await DataUtil.spell.pLoadAll(), ...brew.spell ?? []];
	},
	item: async () => (await Renderer.item.pBuildList()).filter(it => !it._isItemGroup),
};
/** What most of the app needs. Spells and items are larger, and load when they are first needed. */
const BASICS = ["class", "subclass", "race", "background", "feat", "optionalfeature", "aspiration", "language", "action"];

const lower = txt => `${txt ?? ""}`.toLowerCase();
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
		await ExcludeUtil.pInitialise();
		await Promise.all(kinds.map(kind => this.#loading[kind] ??= this.#pLoadKind(kind)));
		return this;
	}

	async #pLoadKind (kind) { this.#lists[kind] = await LOADERS[kind](); }

	isLoaded (kind) { return !!this.#lists[kind]; }

	/** What players can choose from: everything the website shows, by name. `isWithHidden` adds what is switched off there. */
	list (kind, {isWithHidden = false} = {}) {
		if (!this.#lists[kind]) return []; // not loaded yet
		const cache = isWithHidden ? this.#sorted : this.#visible;
		return cache[kind] ??= isWithHidden
			? [...this.#lists[kind]].sort((a, b) => a.name.localeCompare(b.name) || a.source.localeCompare(b.source))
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

	#makeLookup (kind) {
		return new Map(this.#lists[kind].flatMap(it => [it.name, ...(it.alias ?? [])].map(name => [lower(`${name}|${it.source}`), it])).reverse());
	}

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
