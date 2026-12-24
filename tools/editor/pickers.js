import {blockText} from "./fields.js";
import {findRows} from "./database.js";
import {getType} from "./types/index.js";
import {bookTag, h, icon, labelled, pAsk} from "../shared/dom.js";
import {renameIn, withoutTags} from "../shared/text.js";

/** Dialogs to choose something from everything the site knows. `ctx` is what a form knows about its surroundings (see widgets.js). */

const MAX_ROWS = 200;
const HIDE_KEY = "faleria-editor-hide-original"; // what was chosen last

/** A row's name, its details and the book it is from. */
export function rowContent (database, {name, info, source, note}) {
	const {short, name: bookName, color, isHidden} = database.getSource(source);
	return [
		h("span", {class: "row-name"}, name, note && h("span", {class: "row-note"}, note)),
		info && h("span", {class: "row-info"}, info),
		bookTag(short, color, {class: "row-source", title: isHidden ? `${bookName} (hidden on the site)` : bookName}),
	];
}

/**
 * Pick from a long list that can be searched. Gives the picked rows, or null.
 *  pRows         a promise of the rows (see database.js); `kind` is what the filter buttons go by
 *  kinds, kind   [[kind, label]] of the filter buttons, and the one to start with (null: all)
 *  extra         an element to show above the buttons
 */
async function pPick (ctx, {title, pRows, kinds = [], kind = null, search = "", isMulti = false, yes, extra = null}) {
	let rows = null;
	const picked = new Set();
	const input = h("input", {type: "search", placeholder: "Search by name, book or details", ariaLabel: "Search", value: search});
	const filters = h("div", {class: "segments", hidden: kinds.length < 2});
	const listed = h("div", {class: "rows"}, h("p", {class: "hint"}, "Reading the books..."));
	const count = h("span", {class: "hint"});

	const draw = () => {
		filters.replaceChildren(...[[null, "All"], ...kinds].map(([id, label]) => h("button", {type: "button", ariaSelected: String(id === kind), onclick: () => { kind = id; draw(); }}, label)));
		if (!rows) return;
		const found = findRows(kind ? rows.filter(it => it.kind === kind) : rows, input.value);
		listed.replaceChildren(...found.slice(0, MAX_ROWS).map(row => h("button", {
			type: "button",
			class: "row-main",
			ariaPressed: String(picked.has(row)),
			onclick: evt => toggle(row, evt.currentTarget),
			ondblclick: () => { if (!isMulti) dialog().close("yes"); },
		}, rowContent(ctx.database, row))));
		if (!found.length) listed.append(h("p", {class: "hint"}, "Nothing found."));
		if (found.length > MAX_ROWS) listed.append(h("p", {class: "hint"}, `${found.length - MAX_ROWS} more. Type to narrow it down.`));
		listed.scrollTop = 0;
	};
	const toggle = (row, el) => {
		if (picked.has(row)) picked.delete(row);
		else {
			if (!isMulti) {
				picked.clear();
				listed.querySelector("[aria-pressed='true']")?.setAttribute("aria-pressed", "false");
			}
			picked.add(row);
		}
		el.ariaPressed = String(picked.has(row));
		count.textContent = isMulti && picked.size ? `${picked.size} chosen: ${[...picked].map(it => it.name).join(", ")}` : "";
		ctx.preview(picked.has(row) ? row.row ?? null : null);
	};
	const dialog = () => listed.closest("dialog");

	input.oninput = draw;
	draw();
	pRows.then(loaded => { rows = loaded; draw(); }, e => listed.replaceChildren(h("p", {class: "hint"}, `Can't read the books: ${e.message}`)));
	const answer = await pAsk({title, class: "picker", content: [h("label", {class: "search"}, icon("search"), input), filters, listed, count, extra?.el], buttons: [["", "Cancel"], ["yes", yes, "main"]]});
	ctx.preview(null);
	return answer && picked.size ? [...picked] : null;
}

/** Pick entries of the given types. */
export const pPickEntries = (ctx, {types, ...opts}) => pPick(ctx, {
	pRows: ctx.database.pGetRows(types.map(it => it.prop)).then(rows => rows.map(row => ({...row, row, kind: row.type.prop}))),
	kinds: types.map(it => [it.prop, it.plural]),
	...opts,
});

/** Offers to change what a creature is called in copied text: "the goblin" -> "the ogre". */
function renameOption (ctx) {
	const {getCallNames} = ctx.type;
	if (!getCallNames) return null;
	const check = h("input", {type: "checkbox", checked: true});
	const input = h("input", {type: "text", ariaLabel: "New name in the text", value: getCallNames({...ctx.form.orig, name: ctx.form.values.name || "creature"})[0]});
	return {
		el: h("div", {class: "rename"}, h("label", {class: "check"}, check, h("span", {}, "In the text, call it")), input),
		apply: (val, ent) => check.checked && input.value.trim() ? renameIn(val, getCallNames(ent), input.value.trim()) : val,
	};
}

/** Pick named blocks (such as actions) for the field `spec` from any entry like this one. Gives copies of them, or null. */
export async function pPickBlocks (ctx, spec) {
	const {type, database} = ctx;
	const rename = renameOption(ctx);
	const types = (type.blockTypes ?? [type.prop]).map(getType);
	const pRows = database.pGetBlocks(types).then(found => found.map(({id, block, row, others}) => {
		const [name, info] = [withoutTags(block.name), `${row.name}${others ? ` and ${others} more` : ""}`];
		return {name, info, block, row, kind: types.length > 1 ? row.type.prop : id, source: row.source, book: row.book, note: withoutTags(blockText(block) ?? "").split("\n")[0], text: `${name} ${row.name} ${row.source}`.toLowerCase()};
	}));
	const picked = await pPick(ctx, {
		title: `Insert from another ${type.label.toLowerCase()}`,
		pRows,
		kinds: types.length > 1 ? types.map(it => [it.prop, it.plural]) : type.fields.filter(it => it.widget === "blocks").map(it => [it.id, it.label]),
		kind: types.length > 1 ? type.prop : spec.id,
		isMulti: true,
		yes: "Insert",
		extra: rename,
	});
	return picked?.map(({block, row}) => {
		const own = structuredClone(spec.toInsert?.(block, ctx.form.orig.source) ?? block);
		return rename ? rename.apply(own, row.ent) : own;
	}) ?? null;
}

/** Pick an entry to take a section from. Gives that entry in full, or null. */
export async function pPickSource (ctx, section) {
	const {type, database} = ctx;
	const rename = section.fields.some(it => it.widget === "blocks") ? renameOption(ctx) : null;
	const picked = await pPickEntries(ctx, {types: [type], title: `${section.title}: copy from another ${type.label.toLowerCase()}`, yes: "Copy", extra: rename});
	if (!picked) return null;
	const {row} = picked[0];
	const full = type.toOwn(await database.pGetFull(row), ctx.form.orig.source);
	return {row, full: rename ? rename.apply(full, row.ent) : full};
}

/** One of the custom books: its value is the ID. */
export const bookSelect = ({books}, current) => h("select", {}, books.map(it => h("option", {value: it.id, selected: it === current}, it.name)));

/**
 * Ask where a copy goes, whether it stays connected to the original (`canBase`), and whether the site hides the original (`canHide`).
 * Gives {book, isBased, isHiding} or null.
 */
export async function pAskCopy ({library, book, name, canBase, canHide}) {
	const books = bookSelect(library, book);
	const kinds = h("select", {}, h("option", {value: ""}, "A full copy of its own"), h("option", {value: "based"}, "Based on the original: only your changes are saved"));
	const hide = h("input", {type: "checkbox", checked: localStorage.getItem(HIDE_KEY) !== "no"});
	const answer = await pAsk({
		title: `Copy "${name}" to a book`,
		content: [
			labelled("Book", books),
			canBase && labelled("How", kinds),
			canHide && h("label", {class: "check"}, hide, h("span", {}, "Hide the original, so that the site shows only yours")),
		],
		buttons: [["", "Cancel"], ["yes", "Copy", "main"]],
	});
	if (!answer) return null;
	if (canHide) localStorage.setItem(HIDE_KEY, hide.checked ? "yes" : "no");
	return {book: library.books.find(it => it.id === books.value), isBased: canBase && !!kinds.value, isHiding: canHide && hide.checked};
}

export async function pAskBook ({library, book, title}) {
	const books = bookSelect(library, book);
	return await pAsk({title, content: labelled("Book", books), buttons: [["", "Cancel"], ["yes", "OK", "main"]]}) ? library.books.find(it => it.id === books.value) : null;
}

/** Pick an official book. Gives its ID, or null. */
export async function pPickOfficialBook (ctx) {
	const pRows = ctx.database.pGetRows().then(rows => {
		const counts = Map.groupBy(rows.filter(it => !it.book), it => it.source);
		return [...counts].map(([source, entries]) => {
			const {name, short} = ctx.database.getSource(source);
			return {name, info: `${entries.length} entries`, source, book: null, text: `${name} ${short} ${source}`.toLowerCase()};
		});
	});
	return (await pPick(ctx, {title: "Official books", pRows, yes: "Open"}))?.[0].source ?? null;
}
