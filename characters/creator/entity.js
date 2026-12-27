import {h, icon, logError} from "../../tools/shared/dom.js";
import {refOf} from "../model/character.js";
import {bookName, bookShort, entriesOf, factsOf, pGetPicture, pageOf, toText} from "../texts.js";
import {factList, linkButton, searchInput} from "../view.js";
import {drawChoices} from "./choice.js";

/** The steps in which something from the books is picked: an Aspiration, a mortal type, a background. The class has a file of its own. */

const FEW = 10; // options that need no search

/**
 * A list to pick one from, with the one that is picked next to it. On a phone the list makes way for it.
 * `intro(ent)` comes right below its name, and `draw(ent)` below its facts. `isOption` leaves some of them out.
 * With `first`, {is(ent), text, all}, only some are listed, and the button `all` adds the others: nothing is blocked.
 */
export function drawPicker (session, {kind, current, pick, intro = () => null, draw, isOption = () => true, first = null, empty}) {
	const {books, ui} = session;
	const state = ui[`pick/${kind}`] ??= {search: "", isBrowsing: false, showsAll: false};
	const all = books.list(kind).filter(isOption);
	const some = first ? all.filter(first.is) : [];
	const options = some.length && !state.showsAll ? some : all;
	const ent = books.get(kind, current);
	if (!options.length && !ent) return h("p", {class: "note"}, empty);

	const rows = options.map(it => h("button", {type: "button", class: "entity-row", ariaPressed: `${it === ent}`, "data-key": `${kind}/${refOf(it)}`, onclick: () => { state.isBrowsing = false; pick(it === ent ? current : refOf(it)); }}, h("span", {}, it.name), h("small", {title: bookName(it.source)}, bookShort(it.source))));
	const filter = txt => {
		state.search = txt;
		rows.forEach((row, i) => { row.hidden = !options[i].name.toLowerCase().includes(txt); });
	};
	const search = options.length > FEW ? searchInput("Search", state.search, filter, {"data-key": `${kind}/search`}) : null;
	if (state.search) filter(state.search);

	return h("div", {class: `entity ${ent && !state.isBrowsing ? "has-pick" : ""}`},
		h("div", {class: "entity-list"},
			!!some.length && h("div", {class: "entity-first"},
				h("p", {class: "hint"}, first.text),
				h("button", {"type": "button", "class": "text-button", "data-key": `${kind}/all`, "onclick": () => { state.showsAll = !state.showsAll; session.show(); }}, state.showsAll ? "Show only those" : first.all),
			),
			search,
			h("div", {"class": "entity-rows", "data-scroll": kind}, rows),
		),
		h("div", {class: "entity-details"}, ent
			? [
				h("header", {class: "entity-head"},
					h("div", {}, h("h2", {}, ent.name), h("p", {class: "hint"}, bookName(ent.source))),
					h("button", {type: "button", class: "button change", onclick: () => { state.isBrowsing = true; session.show(); }}, "Change"),
					linkButton(pageOf(kind, ent)),
				),
				intro(ent),
				drawPicture(kind, ent),
				factList(factsOf(kind, ent)),
				draw(ent),
			]
			: h("p", {class: "note only-wide"}, icon("back"), "Pick one from the list to read about it.")),
	);
}

const pictures = new Map();
function drawPicture (kind, ent) {
	const box = h("div", {class: "entity-picture", hidden: true});
	const show = url => {
		pictures.set(ent, url);
		if (url) box.append(h("img", {src: url, alt: "", onload: () => { box.hidden = false; }}));
	};
	if (pictures.has(ent)) {
		// Known from before: it keeps its place while the step is drawn again
		show(pictures.get(ent));
		box.hidden = !pictures.get(ent);
	} else pGetPicture(kind, ent).then(show).catch(logError);
	return box;
}

const about = entries => h("section", {class: "about"}, toText(entries));

/* ----- The steps ----- */

export function drawStart (session) {
	const {character, ui} = session;
	const isLevelZero = !character.levels.length;
	const card = (isOn, title, text, onclick) => h("button", {type: "button", class: "big-option", ariaPressed: `${isOn}`, onclick}, h("span", {class: "mark"}, icon("check")), h("strong", {}, title), h("span", {}, text));
	return [
		h("div", {class: "big-options"},
			card(isLevelZero, "Level 0", "Before any class. The character only has an Aspiration, and grows into a class during play.", () => session.change(it => { ui.levels = it.levels; it.levels = []; })),
			card(!isLevelZero, "Level 1 or higher", "The character has a class, which is where you set its level. It can also have an Aspiration from before.", () => { if (isLevelZero) session.change(it => { it.levels = ui.levels?.length ? ui.levels : [{class: null}]; }); }),
		),
		h("section", {class: "sub-step"},
			h("header", {},
				h("h2", {}, isLevelZero ? "Aspiration" : "Aspiration from before"),
				character.aspiration
					? h("button", {type: "button", class: "text-button", onclick: () => session.change(it => { it.aspiration = null; })}, "Play without one")
					: h("span", {class: "progress"}, "Optional"),
			),
			h("p", {class: "hint"}, isLevelZero ? "What the character hopes to become. It gives hit points, proficiencies and equipment until level 1." : "What the character was before level 1. It leaves a small bonus."),
			drawPicker(session, {
				kind: "aspiration",
				current: character.aspiration,
				pick: ref => session.change(it => { it.aspiration = ref; }),
				draw: ent => [drawChoices(session, "start"), about(entriesOf(ent))],
				empty: "There are no Aspirations in the books yet.",
			}),
		),
	];
}

export const drawRace = session => drawPicker(session, {
	kind: "race",
	current: session.character.race,
	pick: ref => session.change(it => { it.race = ref; }),
	draw: ent => [drawChoices(session, "race"), about(entriesOf(ent))],
	empty: "There are no mortal types in the books.",
});

export const drawBackground = session => drawPicker(session, {
	kind: "background",
	current: session.character.background,
	pick: ref => session.change(it => { it.background = ref; }),
	draw: ent => [drawChoices(session, "background"), ent.ability && h("p", {class: "warning"}, "In Faleria, the ability scores and the feat of a background aren't used."), about(entriesOf(ent))],
	empty: "There are no backgrounds in the books.",
});
