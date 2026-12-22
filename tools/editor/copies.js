import {FormError, asList, clone, isObject, isSame} from "./fields.js";

/**
 * Entries based on another one: `_copy` names the base, and the entry stores only what differs.
 * The site's own code works out the full stat block; this file does the reverse, turning an edited one back into differences.
 */

// Lists of named blocks, stored one changed block at a time (`_mod`). Other keys are stored whole when they differ.
const NAMED_LISTS = ["trait", "action", "bonus", "reaction", "legendary", "mythic"];
const ADDED_BY_SITE = ["__prop", "_isCopy", "_copy_templates"];

/** The entry without what never needs storing: the site's own marks, and nulls (the same as a missing key). */
const cleaned = ent => Object.fromEntries(Object.entries(ent).filter(([k, v]) => v !== null && !ADDED_BY_SITE.includes(k)));

export const getBase = ent => isObject(ent._copy) && ent._copy.name && ent._copy.source ? {name: ent._copy.name, source: ent._copy.source} : null;

export class Copies {
	/**
	 * @param site The site's code: the preview frame's window (or globalThis in tests).
	 * @param pFind (prop, name, source, like) => any entry as it is stored, or nothing (see database.js).
	 */
	constructor (site, pFind) {
		// The site's code doesn't recognise lists made in another window
		this._toSite = ent => site.JSON.parse(JSON.stringify(ent));
		this._DataUtil = site.DataUtil;
		this._pFind = pFind;
	}

	/** What `ent` is based on, as its full self. */
	async _pGetBase (prop, ent, depth) {
		const base = getBase(ent);
		if (!base) throw new FormError("\"_copy\" needs a name and a source.");
		if (depth > 20) throw new FormError("Entries are based on each other in a circle.");
		const stored = await this._pFind(prop, base.name, base.source, ent._copy);
		if (!stored) throw new FormError(`Can't find "${base.name}" (${base.source}), which this is based on.`);
		return {
			site: this._DataUtil[prop],
			full: await this.pResolve(prop, stored, depth + 1),
			templates: ent._copy._templates ? (await this._DataUtil.loadJSON("data/bestiary/template.json")).monsterTemplate : [],
		};
	}

	_apply ({site, full, templates}, ent) {
		const out = this._toSite(ent);
		try {
			this._DataUtil.generic.copyApplier.getCopy(site, this._toSite(full), out, templates);
		} catch (e) {
			throw new FormError(e.message);
		}
		return cleaned(clone(out));
	}

	/** The full entry, as the site shows it. */
	async pResolve (prop, ent, depth = 0) {
		return ent._copy ? this._apply(await this._pGetBase(prop, ent, depth), ent) : clone(ent);
	}

	/** The entry to store for the edited entry `full`, where `stored` is how it was stored before. */
	async pMakeCopy (prop, full, stored) {
		const base = await this._pGetBase(prop, stored, 0);
		const wanted = cleaned(full);
		const isRight = ent => isSame(this._apply(base, ent), wanted);
		if (isRight(stored)) return stored;

		const {_mod: mods, ...plain} = stored._copy;
		const attempts = [
			() => mods && this._build(base, wanted, {...plain, _mod: mods}),
			() => this._build(base, wanted, plain),
			() => this._build(base, wanted, plain, {isWhole: true}),
			() => this._build(base, wanted, {...plain, _templates: undefined}, {isWhole: true}),
		];
		for (const attempt of attempts) {
			try {
				const ent = attempt();
				if (ent && isRight(ent)) return inOrderOf(ent, stored);
			} catch (e) {
				if (!(e instanceof FormError)) throw e;
			}
		}
		throw new FormError("These changes can't be stored as differences from what it's based on.");
	}

	/** An entry that turns the base into `wanted`. `isWhole` stores every key that differs as a whole. */
	_build (base, wanted, meta, {isWhole = false} = {}) {
		const ent = {name: wanted.name, source: wanted.source, _copy: cleaned(clone(meta))};
		for (const k of Object.keys(ent._copy)) if (ent._copy[k] === undefined) delete ent._copy[k];
		const before = this._apply(base, ent);

		for (const k of new Set([...Object.keys(before), ...Object.keys(wanted)])) {
			if (["name", "source"].includes(k) || isSame(before[k], wanted[k])) continue;
			const changes = !isWhole && NAMED_LISTS.includes(k) && before[k] && wanted[k] ? getListChanges(before[k], wanted[k]) : null;
			if (!changes) ent[k] = wanted[k] === undefined ? null : clone(wanted[k]);
			else (ent._copy._mod ??= {})[k] = [...asList(ent._copy._mod?.[k]), ...changes];
		}
		for (const [k, v] of Object.entries(ent._copy._mod ?? {})) if (Array.isArray(v) && v.length === 1) ent._copy._mod[k] = v[0];
		return ent;
	}
}

/** The `_mod` changes that turn one list of named blocks into another, or null if they can't (reordered, or names not unique). */
function getListChanges (before, after) {
	const byName = list => {
		const map = new Map(list.map(it => [isObject(it) && typeof it.name === "string" ? it.name : "", it]));
		return map.size === list.length && !map.has("") ? map : null;
	};
	const [old, wanted] = [byName(before), byName(after)];
	if (!old || !wanted) return null;

	const removed = [...old.keys()].filter(name => !wanted.has(name));
	const kept = [...old.keys()].filter(name => wanted.has(name));
	if (!isSame(kept, [...wanted.keys()].filter(name => old.has(name)))) return null;

	const out = [];
	if (removed.length) out.push({mode: "removeArr", names: removed.length === 1 ? removed[0] : removed});
	for (const name of kept) if (!isSame(old.get(name), wanted.get(name))) out.push({mode: "replaceArr", replace: name, items: clone(wanted.get(name))});
	let len = kept.length;
	after.forEach((block, index) => {
		if (old.has(block.name)) return;
		out.push(index === len ? {mode: "appendArr", items: clone(block)} : {mode: "insertArr", index, items: clone(block)});
		len++;
	});
	return out.length ? out : null;
}

/** Keys in a stable order: name, source, _copy, then as in the stored entry, then new ones. */
function inOrderOf (ent, stored) {
	const keys = new Set(["name", "source", "_copy", ...Object.keys(stored), ...Object.keys(ent)]);
	return Object.fromEntries([...keys].filter(k => k in ent).map(k => [k, ent[k]]));
}
