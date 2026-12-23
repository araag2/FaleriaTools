import {h, icon, labelled, pAsk} from "../shared/dom.js";

/** What a custom book is called and how the site shows it: a dialog for a new book, or for one that exists. */

const NEW_COLORS = ["#c0392b", "#d35400", "#b7791f", "#5c8a1f", "#1e8449", "#148f77", "#2471a3", "#4a55c4", "#7d3cb5", "#b03a7c"];

/** An ID for a new book: the initials of its name without "the" and "a", or a short name as it is. */
function suggestId (name, isTaken) {
	const words = name.normalize("NFD").replace(/[^\sA-Za-z0-9-]/g, "").split(/[\s-]+/).filter(it => it && !/^(the|an?)$/i.test(it));
	const base = (words.length > 1 ? words.map(it => it[0]).join("") : words[0] ?? "").replace(/^\d+/, "").slice(0, 12);
	if (!base) return "";
	for (let i = 1; ; i++) {
		const id = i > 1 || base.length < 2 ? `${base}${i}` : base;
		if (!isTaken(id)) return id;
	}
}

/** Pick a color, or none. Gives {el, value}, where `value` is "#rrggbb" or "". */
function colorPicker (value) {
	const input = h("input", {type: "color", class: "swatch", value: value || "#888888", ariaLabel: "Color"});
	const none = h("button", {type: "button", class: "text-button", onclick: () => set("")}, "No color");
	const picker = {el: h("div", {class: "color-picker"}, input, none), value};
	const set = val => {
		picker.value = val;
		input.classList.toggle("is-empty", !val);
		none.hidden = !val;
	};
	input.oninput = () => set(input.value);
	set(value);
	return picker;
}

/** Ask for the details of a book, or of a new one. Gives {id, details, isTagged} for the library, or null. */
export async function pAskBookDetails ({library, database}, book = null) {
	const officialIds = await database.pGetOfficialIds();
	const source = book?.source ?? {};
	const input = (value = "", props = {}) => h("input", {type: "text", value, ...props});
	const name = input(source.full, {placeholder: "Faleria Beginner's Guide"});
	const id = input(book?.id, {disabled: !!book, placeholder: "FBG"});
	const abbreviation = input(source.abbreviation === book?.id ? "" : source.abbreviation, {placeholder: "The same as the ID"});
	const authors = input((source.authors ?? []).join(", "), {placeholder: "Separated by commas"});
	const version = input(source.version, {placeholder: "1.0.0"});
	const url = input(source.url, {placeholder: "https://"});
	const color = colorPicker(book ? book.color ?? "" : NEW_COLORS[library.books.length % NEW_COLORS.length]);
	const isTagged = h("input", {type: "checkbox", checked: book ? library.config.isTagged(book.id) : true});

	let isOwnId = !!book;
	id.oninput = () => { isOwnId = !!id.value; };
	name.oninput = () => { if (!isOwnId) id.value = suggestId(name.value, it => !!library.checkId(it, officialIds)); };

	const answer = await pAsk({
		title: book ? "Book details" : "New book",
		class: "question is-wide",
		content: [
			labelled("Name", name),
			h("div", {class: "fields"},
				h("label", {class: "field"}, h("span", {class: "label"}, "ID"), id, h("span", {class: "hint"}, book ? "Entries refer to it, so it can't change." : "Short and without spaces. It can't change later.")),
				h("div", {class: "field"}, h("span", {class: "label"}, "Color of its name on the site"), color.el),
			),
			h("label", {class: "check"}, isTagged, h("span", {}, "Put it in the \"Faleria\" group of the site's source filter")),
			h("details", {class: "more"}, h("summary", {}, icon("open"), "More"), h("div", {class: "fields"},
				labelled("Short name", abbreviation),
				labelled("Version", version),
				labelled("Authors", authors),
				labelled("Website", url),
			)),
		],
		buttons: [["", "Cancel"], ["yes", book ? "Save" : "Create book", "main"]],
		check: () => {
			if (!name.value.trim()) return "The book needs a name.";
			return book ? "" : library.checkId(id.value.trim(), officialIds);
		},
	});
	return answer && {
		id: id.value.trim(),
		isTagged: isTagged.checked,
		details: {
			full: name.value.trim(),
			abbreviation: abbreviation.value.trim(),
			authors: authors.value.split(",").map(it => it.trim()).filter(Boolean),
			version: version.value.trim(),
			url: url.value.trim(),
			color: color.value,
		},
	};
}
