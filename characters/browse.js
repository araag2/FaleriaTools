import {bookShort, entriesOf, factsOf, pageOf, toText} from "./texts.js";
import {factList, linkButton, searchInput} from "./view.js";
import {h, icon} from "../tools/shared/dom.js";
import {showDetails} from "./details.js";

/** A list of the books to add things from: search, read, and add as many as needed. */

const SHOWN = 60;

const drawEntry = (kind, ent) => [factList(factsOf(kind, ent)), toText(entriesOf(ent)), ent.entriesHigherLevel && toText(ent.entriesHigherLevel)];

/**
 * `getList({isWithHidden})` gives entries, `filters` are [label, test], and `drawInfo(ent)` gives what to show next to a name.
 * `more` are further things to filter by, each with its own list: {all: "Any challenge", filters}.
 * `add(ent)` adds one, with `label` on its button, and `top` is anything to show above the search. `filter` is the label of the one to start with.
 * While `isLoading()`, the list isn't complete. Gives a function that draws the list again.
 */
export function showBrowser ({title, kind, getList, filters = [], filter = "", more = [], drawInfo = ent => bookShort(ent.source), drawText = ent => drawEntry(kind, ent), add, label = "Add", hidden = "Also from books that are switched off on the site", top = null, isLoading = () => false}) {
	const state = {search: "", filter, shown: SHOWN, isWithHidden: false};
	const tests = more.map(() => null);
	const rows = h("div", {class: "option-rows"});

	const drawRow = ent => {
		const row = h("div", {class: "option-row"});
		const toggle = () => {
			const text = row.querySelector(".option-text");
			if (text) text.remove();
			else row.append(h("div", {class: "option-text"}, drawText(ent)));
		};
		const button = h("button", {type: "button", class: "button add-button", onclick: () => { button.replaceChildren(icon("check"), "Added"); add(ent); }}, icon("add"), label);
		row.append(h("button", {type: "button", class: "option-main", onclick: toggle}, h("span", {class: "option-name"}, ent.name), h("span", {class: "option-info"}, drawInfo(ent))), linkButton(pageOf(kind, ent)) || "", button);
		return row;
	};
	const draw = () => {
		const [, test = () => true] = filters.find(([label]) => label === state.filter) ?? [];
		const found = getList(state).filter(it => it.name.toLowerCase().includes(state.search) && test(it) && tests.every(other => !other || other(it)));
		// The names that start with what is typed come first
		if (state.search) found.sort((a, b) => b.name.toLowerCase().startsWith(state.search) - a.name.toLowerCase().startsWith(state.search));
		rows.replaceChildren(
			...found.slice(0, state.shown).map(drawRow),
			...(found.length > state.shown ? [h("button", {type: "button", class: "text-button", onclick: () => { state.shown += SHOWN; draw(); }}, `Show more of the ${found.length}`)] : []),
			...(isLoading() ? [h("p", {class: "hint"}, "Loading the books...")] : found.length ? [] : [h("p", {class: "hint"}, "Nothing with that name.")]),
		);
	};
	const change = more => { Object.assign(state, {shown: SHOWN}, more); draw(); };
	draw();
	showDetails({
		title,
		isWide: true,
		content: [
			top,
			h("div", {class: "browse-bar"},
				searchInput("Search", "", search => change({search})),
				!!filters.length && h("select", {ariaLabel: "Which kind", onchange: evt => change({filter: evt.target.value})}, h("option", {value: ""}, "Everything"), filters.map(([label]) => h("option", {value: label, selected: label === filter}, label))),
				more.map(({all, filters: list}, i) => h("select", {ariaLabel: all, onchange: evt => { tests[i] = list[evt.target.selectedIndex - 1]?.[1]; change(); }}, h("option", {}, all), list.map(([label]) => h("option", {}, label)))),
			),
			h("label", {class: "check"}, h("input", {type: "checkbox", onchange: evt => change({isWithHidden: evt.target.checked})}), hidden),
			rows,
		],
	});
	return draw;
}
