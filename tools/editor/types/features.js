import {clone, isObject} from "../fields.js";
import {toOwn} from "./base.js";

/**
 * The features of classes and subclasses. In a book each is an entry of its own ("classFeature"), which the class lists by reference:
 * "Rage|Barbarian|PHB|1", or {classFeature: "...", gainSubclassFeature: true} where players get something from their subclass.
 * The editor shows a class with its features in it, under "_features" ("_gainSubclassFeature" is that mark). Nothing else sees these keys.
 */

const DEFAULT_SOURCE = "phb";

/**
 * @param prop    the type of the features
 * @param refs    the key of the class (or subclass) that lists them
 * @param idKeys  what a feature says about whom it belongs to, as name, source, name, source...
 * @param getIds  the same for the class itself; its book is `source` if it doesn't say
 */
function makeParts ({prop, refs, idKeys, getIds}) {
	const refType = `ref${prop[0].toUpperCase()}${prop.slice(1)}`;

	/** What tells features apart, from the texts of a reference. Leaving out a source means the 2014 Player's Handbook, or that of the class. */
	const toKey = (name, ids, level, source) => {
		const owner = ids.map((it, i) => String(it || (i % 2 ? DEFAULT_SOURCE : "")).toLowerCase());
		return {owner: owner.join("|"), key: [name, ...owner, level, source || owner.at(-1)].join("|").toLowerCase()};
	};
	const keyOfUid = uid => {
		const [name, ...parts] = uid.split("|").map(it => it.trim());
		return toKey(name, idKeys.map((_, i) => parts[i]), parts[idKeys.length] ?? "", parts[idKeys.length + 1]);
	};
	const keyOf = part => toKey(part.name, idKeys.map(k => part[k]), part.level ?? "", part.source);
	const keyOfOwner = (ent, source) => toKey("", getIds(ent, source)).owner;
	const uidOf = ref => typeof ref === "string" ? ref : isObject(ref) && typeof ref[prop] === "string" ? ref[prop] : null;
	const toUid = part => [part.name, ...idKeys.map(k => part[k]), part.level, ...(part.source && part.source !== part[idKeys.at(-1)] ? [part.source] : [])].join("|");
	const levelOf = part => Number.isInteger(part.level) ? part.level : 99;

	/** Every reference inside a feature's text, such as those of a subclass's first feature to the rest. */
	const getNested = (val, out = []) => {
		if (Array.isArray(val)) val.forEach(it => getNested(it, out));
		else if (isObject(val)) {
			if (val.type === refType && val[prop]) out.push(val);
			else Object.values(val).forEach(it => getNested(it, out));
		}
		return out;
	};
	const getNestedKeys = features => new Set(getNested(features.map(it => it.entries)).map(it => keyOfUid(it[prop]).key));

	return {
		prop,

		/** Entries with their features, from the `features` of the same place. `source` is that of a book's own entries. */
		join: (ents, features, source) => {
			const byKey = new Map(features.map(it => [keyOf(it).key, it]));
			const byOwner = Map.groupBy(features, it => keyOf(it).owner);
			/** Official subclasses for the 2024 rules can have features that are those of 2014 at another level. */
			const getFull = it => {
				if (!it._copy) return it;
				const {_copy, ...rest} = it;
				const base = !_copy._mod && byKey.get(keyOf(_copy).key);
				return base ? {...base, ...rest} : it;
			};
			return ents.map(ent => {
				if (ent._copy) return ent[refs] ? {...ent, _features: ent[refs].map(ref => byKey.get(keyOfUid(uidOf(ref)).key)).filter(Boolean).map(getFull)} : ent;
				const order = new Map();
				const gains = new Set();
				(ent[refs] ?? []).forEach((ref, i) => {
					const uid = uidOf(ref);
					if (!uid) return;
					const {key} = keyOfUid(uid);
					if (!order.has(key)) order.set(key, i);
					if (ref.gainSubclassFeature) gains.add(key);
				});
				const own = byOwner.get(keyOfOwner(ent, source)) ?? [];
				const nested = getNestedKeys(own);
				const rank = key => order.get(key) ?? order.size + (nested.has(key) ? 0 : 1);
				return {
					...ent,
					_features: own
						.map(it => ({part: it, key: keyOf(it).key}))
						.sort((a, b) => levelOf(a.part) - levelOf(b.part) || rank(a.key) - rank(b.key))
						.map(({part, key}) => gains.has(key) ? {...part, _gainSubclassFeature: true} : part),
				};
			});
		},

		/** The reverse: {main: the entry with its references, features: its features, or null if it doesn't show them}. `old` is the entry it replaces. */
		split: ({_features: features, ...ent}, source, old = ent) => {
			if (!Array.isArray(features)) return {main: ent, features: null};
			const ids = getIds(ent, source);
			const own = new Set([...features.map(it => keyOf(it).owner), keyOfOwner(ent, source), keyOfOwner(old, source)]); // also as it was before a new name
			const oldRefs = new Map((ent[refs] ?? []).filter(uidOf).map(ref => [keyOfUid(uidOf(ref)).key, ref]));
			const all = features
				.map(({_gainSubclassFeature: isGain = false, ...it}) => ({isGain, part: {...clone(it), ...Object.fromEntries(idKeys.map((k, i) => [k, ids[i]])), source: it.source ?? ids.at(-1)}}))
				.sort((a, b) => levelOf(a.part) - levelOf(b.part));
			for (const ref of getNested(all.map(it => it.part.entries))) {
				const {owner} = keyOfUid(ref[prop]);
				if (owner !== keyOfOwner(ent, source) && own.has(owner)) ref[prop] = withIds(ref[prop], ids);
			}
			const nested = getNestedKeys(all.map(it => it.part));

			const list = all.filter(it => !nested.has(keyOf(it.part).key)).map(({part, isGain}) => {
				const ref = oldRefs.get(keyOf(part).key);
				if (ref && !!ref.gainSubclassFeature === isGain) return ref;
				return isGain ? {[prop]: toUid(part), gainSubclassFeature: true} : toUid(part);
			});
			// References to another class's features (a reprint that uses the original's) stay where they were
			(ent[refs] ?? []).forEach((ref, i) => {
				const uid = uidOf(ref);
				if (uid && !own.has(keyOfUid(uid).owner)) list.splice(Math.min(i, list.length), 0, ref);
			});
			return {main: {...ent, [refs]: list}, features: all.map(it => it.part)};
		},

		isOwner: (ent, part, source) => keyOf(part).owner === keyOfOwner(ent, source),

		/** The features of an entry that is copied to the book `source`. Those that the first one lists inside its text come after it instead. */
		toOwn: (features, source) => features.map(it => ({
			...toOwn(it, source),
			...(Array.isArray(it.entries) ? {entries: it.entries.filter(entry => !(isObject(entry) && entry.type === refType))} : {}),
		})),
	};

	/** A reference that names another owner. */
	function withIds (uid, ids) {
		const [name, ...parts] = uid.split("|");
		const sourceAt = idKeys.length + 1;
		return [name, ...ids, parts[idKeys.length] ?? "", ...(parts[sourceAt] && parts[sourceAt] !== parts[idKeys.length - 1] ? [parts[sourceAt]] : [])].join("|");
	}
}

export const CLASS_PARTS = makeParts({
	prop: "classFeature",
	refs: "classFeatures",
	idKeys: ["className", "classSource"],
	getIds: (ent, source) => [ent.name, ent.source ?? source],
});
export const SUBCLASS_PARTS = makeParts({
	prop: "subclassFeature",
	refs: "subclassFeatures",
	idKeys: ["className", "classSource", "subclassShortName", "subclassSource"],
	getIds: (ent, source) => [ent.className, ent.classSource, ent.shortName, ent.source ?? source],
});

/** The levels at which a class, as it is stored, gives a subclass feature. */
export const getSubclassLevels = cls => (cls.classFeatures ?? []).filter(it => it.gainSubclassFeature).map(it => Number(it.classFeature.split("|")[3]));
