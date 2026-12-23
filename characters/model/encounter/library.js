/**
 * How the DM keeps encounters: in folders, and with tags. The `folder` of an encounter is a path such as "Act 1/The old mine", or "" without one.
 * Its `tags` are [{name, color}]: one with the same name is the same tag in all of them.
 */

const isSame = (a, b) => a.toLowerCase() === b.toLowerCase();
const compare = (a, b) => a.localeCompare(b, undefined, {numeric: true});

/* ----- Folders ----- */

const split = path => path.split("/").map(it => it.trim()).filter(Boolean);
export const cleanPath = path => typeof path === "string" ? split(path).join("/") : "";
export const nameOfFolder = path => split(path).at(-1) ?? "";
export const parentOf = path => split(path).slice(0, -1).join("/");
export const isInFolder = (path, folder) => !folder || path === folder || path.startsWith(`${folder}/`);

function compareFolders (a, b) {
	const [as, bs] = [split(a), split(b)];
	const i = as.findIndex((it, at) => it !== bs[at]);
	return i < 0 ? as.length - bs.length : i >= bs.length ? 1 : compare(as[i], bs[i]);
}
/** All folders as a tree from top to bottom: {path, name, depth, count}. `kept` are the paths of others, that may be empty. */
export function listFolders (encounters, kept = []) {
	const paths = new Set();
	for (let path of [...encounters.map(it => it.folder), ...kept]) for (; path; path = parentOf(path)) paths.add(path);
	return [...paths].sort(compareFolders).map(path => ({path, name: nameOfFolder(path), depth: split(path).length - 1, count: encounters.filter(it => isInFolder(it.folder, path)).length}));
}
/** Where something is once the folder `from` became `to`. */
export const pathAfter = (path, from, to) => isInFolder(path, from) ? cleanPath(`${to}/${path.slice(from.length)}`) : path;

/* ----- Tags ----- */

export const cleanTags = tags => Array.isArray(tags) ? tags.filter(it => it?.name && typeof it.name === "string").map(({name, color}) => ({name, color: typeof color === "string" ? color : ""})) : [];
export const hasTag = ({tags}, name) => tags.some(it => isSame(it.name, name));
/** All that there are: {name, color, count} */
export function listTags (encounters) {
	const out = [];
	for (const {name, color} of encounters.flatMap(it => it.tags)) {
		const known = out.find(it => isSame(it.name, name));
		if (known) known.count++;
		else out.push({name, color, count: 1});
	}
	return out.sort((a, b) => compare(a.name, b.name));
}
export function addTag (encounter, {name, color}) {
	if (!hasTag(encounter, name)) encounter.tags.push({name, color});
}
export function takeTag (encounter, name) {
	encounter.tags = encounter.tags.filter(it => !isSame(it.name, name));
}
/** Give a tag another name or color. If there is one with that name already, they become one. */
export function changeTag (encounter, name, more) {
	const at = encounter.tags.findIndex(it => isSame(it.name, name));
	if (at < 0) return;
	const tag = {...encounter.tags[at], ...more};
	encounter.tags = encounter.tags.map((it, i) => i === at ? tag : it).filter((it, i) => i === at || !isSame(it.name, tag.name));
}

/* ----- Finding them ----- */

/** The orders that a list can have. */
const SORTS = {
	changed: (a, b) => b.changed - a.changed,
	name: (a, b) => !a.encounter.name - !b.encounter.name || compare(a.encounter.name, b.encounter.name),
};
/**
 * Those of the records {encounter, title, changed} that the DM looks for, in order. `folder` is a path, "" for everything, or null for what is in none.
 * `search` looks for each word in the name, the creatures, the tags and the folder, and with several `tags`, it has them all.
 */
export function findEncounters (records, {folder = "", search = "", tags = [], sort = "changed"}) {
	const words = search.toLowerCase().split(/\s+/).filter(Boolean);
	return records.filter(({encounter, title}) => {
		if (folder === null ? encounter.folder : !isInFolder(encounter.folder, folder)) return false;
		if (!tags.every(it => hasTag(encounter, it))) return false;
		const text = [encounter.name, title, encounter.folder, ...encounter.tags.map(it => it.name)].join(" ").toLowerCase();
		return words.every(it => text.includes(it));
	}).sort(SORTS[sort] ?? SORTS.changed);
}

/* ----- What is in one ----- */

/** The fighters of an encounter as built, the same ones together: [{key, base, side, isReserve, count, down, ac, hp, left, one}], where `one` is the first of them. */
export function groupFighters ({fighters, reserve}) {
	const groups = new Map();
	for (const it of [...fighters, ...reserve]) {
		const key = [it.side, it.isReserve, it.hero ?? it.base, it.ac, it.hp].join("/");
		const group = groups.get(key) ?? {key, base: it.base, side: it.side, isReserve: it.isReserve, count: 0, down: 0, ac: it.ac, hp: 0, left: 0, one: it};
		groups.set(key, {...group, count: group.count + 1, down: group.down + it.isDown, hp: group.hp + it.hp, left: group.left + it.left});
	}
	return [...groups.values()];
}
