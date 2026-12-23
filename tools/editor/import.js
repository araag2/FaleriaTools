import {FormError, asList, isObject} from "./fields.js";
import {Book, getEntries} from "./books.js";
import {allTypes, getType, guessType} from "./types/index.js";
import {h, icon, labelled, pAsk} from "../shared/dom.js";

/** Entries from elsewhere: what other people made, or what the site's own homebrew builder gives. */

const isSameText = (a, b) => a.toLowerCase() === b.toLowerCase();

/** Everything that refers to the books `ids` refers to `id` instead, also in texts: {@spell Frost|Old}, or "Rage|Barbarian|Old|1". */
function moveSources (val, ids, id, key = "") {
	if (Array.isArray(val)) return val.map(it => moveSources(it, ids, id, key));
	if (isObject(val)) return Object.fromEntries(Object.entries(val).map(([k, it]) => [k, moveSources(it, ids, id, k)]));
	if (typeof val !== "string") return val;
	if (/source$/i.test(key)) return ids.some(it => isSameText(it, val)) ? id : val;
	return val.replace(new RegExp(`\\|(?:${ids.map(it => RegExp.escape(it)).join("|")})(?=[|}]|$)`, "gi"), `|${id}`);
}

/**
 * Read one entry, a list of them, or a whole book file, as entries of the book `id`: {entries: [{type, ent}], unclear}.
 * `unclear` is the name of an entry that could be of any type, unless `type` says what they are.
 */
export function parseImport (text, id, type = null) {
	let data;
	try {
		data = JSON.parse(text);
	} catch (e) {
		throw new FormError(`This isn't valid JSON: ${e.message}.`);
	}

	if (Array.isArray(data) || (isObject(data) && "name" in data)) {
		const byType = new Map();
		for (const ent of asList(data)) {
			if (!isObject(ent) || typeof ent.name !== "string") throw new FormError("Every entry needs a name.");
			const {prop} = type ?? guessType(ent) ?? {};
			if (!prop) return {entries: [], unclear: ent.name};
			byType.set(prop, [...(byType.get(prop) ?? []), ent]);
		}
		data = Object.fromEntries(byType);
	}
	if (!isObject(data)) throw new FormError("This has no entries in it.");

	const {_meta, ...lists} = data;
	const ids = asList(_meta?.sources).map(it => it?.json).filter(it => typeof it === "string" && it);
	const known = Object.fromEntries(Object.entries(lists)
		.map(([prop, ents]) => [prop, Array.isArray(ents) ? ents.filter(it => isObject(it) && typeof (it.name ?? it.raceName) === "string") : []])
		.filter(([, ents]) => ents.length));
	const own = ids.length ? moveSources(known, ids, id) : known;
	const types = [...new Set([...allTypes(), ...Object.keys(own).map(getType)])];
	const entries = types.flatMap(it => getEntries(own, ids[0] ?? id, it).map(({ent}) => ({type: it, ent: it.toOwn(ent, id)})));
	if (!entries.length) throw new FormError("This has no entries in it. It should be an entry with a \"name\", a list of them, or a book file.");
	return {entries, unclear: null};
}

const CLASHES = [["replace", "Replace the ones in the book"], ["rename", "Keep both: the new ones get a number"], ["skip", "Keep the ones in the book"]];

/** "2 spells and 1 item" */
export function describeEntries (types) {
	const parts = [...Map.groupBy(types, it => it)].map(([type, all]) => `${all.length} ${(all.length > 1 ? type.plural : type.label).toLowerCase()}`);
	return parts.length > 1 ? `${parts.slice(0, -1).join(", ")} and ${parts.at(-1)}` : parts[0];
}

/** Ask what to import, and where to. Gives {book, entries, onClash} or null. */
export async function pAskImport ({library, book}) {
	const books = h("select", {}, library.books.map(it => h("option", {value: it.id, selected: it === book}, it.name)));
	const text = h("textarea", {class: "json-input", spellcheck: false, ariaLabel: "What to import", placeholder: "Paste an entry, a list of entries or a whole book file here"});
	const file = h("input", {type: "file", accept: ".json,application/json", hidden: true});
	const kinds = h("select", {}, h("option", {value: ""}, "Choose..."), allTypes().map(it => h("option", {value: it.prop}, it.label)));
	const clashes = h("select", {}, CLASHES.map(([value, label]) => h("option", {value}, label)));
	const [kindField, clashField] = [labelled("What is it?", kinds, {hidden: true}), labelled("Already in the book", clashes, {hidden: true})];
	const note = h("p", {class: "hint", role: "status"});
	let entries = [];
	let problem = "";

	/** Say what is in the text, and show the questions that it raises. */
	const read = () => {
		const target = library.getBook(books.value);
		[entries, problem] = [[], ""];
		try {
			if (!text.value.trim()) problem = "Paste something, or choose a file.";
			else {
				const found = parseImport(text.value, target.id, kinds.value ? getType(kinds.value) : null);
				entries = found.entries;
				if (found.unclear) problem = `Choose what "${found.unclear}" is.`;
				kindField.hidden = !found.unclear && !kinds.value;
			}
		} catch (e) {
			if (!(e instanceof FormError)) throw e;
			problem = e.message;
		}
		const clashing = entries.filter(({type, ent}) => target.findClash(type, ent) >= 0).length;
		clashField.hidden = !clashing;
		note.textContent = !text.value.trim() ? "" : problem || `Found ${describeEntries(entries.map(it => it.type))}. ${clashing ? `The book already has ${clashing} of ${entries.length === 1 ? "this name" : "these names"}.` : ""}`;
	};
	const readAnew = () => {
		kinds.value = "";
		kindField.hidden = true;
		read();
	};
	const readFile = async it => {
		if (!it) return;
		text.value = await it.text();
		readAnew();
	};
	file.onchange = () => readFile(file.files[0]);
	text.oninput = readAnew;
	text.ondragover = evt => evt.preventDefault();
	text.ondrop = evt => {
		if (!evt.dataTransfer.files.length) return;
		evt.preventDefault();
		readFile(evt.dataTransfer.files[0]);
	};
	books.onchange = kinds.onchange = read;

	const answer = await pAsk({
		title: "Import",
		class: "question is-wide",
		content: [
			text,
			h("div", {class: "import-bar"}, h("button", {type: "button", class: "text-button", onclick: () => file.click()}, icon("file"), "Choose a file..."), note),
			file,
			h("div", {class: "fields"}, labelled("Into", books), kindField, clashField),
		],
		buttons: [["", "Cancel"], ["yes", "Import", "main"]],
		check: () => { read(); return problem; },
	});
	return answer && {book: library.getBook(books.value), entries, onClash: clashes.value};
}
