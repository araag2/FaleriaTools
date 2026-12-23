import {h, icon} from "../tools/shared/dom.js";

/** Small parts that the list, the creator and the sheet share. */

/** An icon of the site's icon font, for what shared/dom.js has no line icon for. */
export const glyph = name => h("i", {class: `fas fa-${name} glyph`, ariaHidden: "true"});

/** "+3", with a real minus sign. */
export const signed = value => `${value < 0 ? "−" : "+"}${Math.abs(value)}`;

/** Change a part of the page without losing the user's place: what has a `data-key` gets the focus back, with the cursor where it was. */
export function keepPlace (el, change) {
	const active = el.contains(document.activeElement) ? document.activeElement : null;
	const key = active?.dataset.key;
	// The same thing can be on two cards
	const findAll = () => key ? [...el.querySelectorAll(`[data-key="${CSS.escape(key)}"]`)] : [];
	const at = findAll().indexOf(active);
	const selected = ["search", "text", "textarea"].includes(active?.type) ? [active.selectionStart, active.selectionEnd] : null;
	const {scrollY} = window;
	const scrolled = new Map([...el.querySelectorAll("[data-scroll]")].map(it => [it.dataset.scroll, it.scrollTop]));
	change();
	for (const it of el.querySelectorAll("[data-scroll]")) it.scrollTop = scrolled.get(it.dataset.scroll) ?? 0;
	if (window.scrollY !== scrollY) scrollTo(0, scrollY);
	if (active && active === document.activeElement) return;
	const next = findAll().at(at) ?? findAll()[0];
	next?.focus({preventScroll: true});
	if (selected) next?.setSelectionRange(...selected);
}

/** Draw a part of the page again. */
export const redraw = (el, ...children) => keepPlace(el, () => fill(el, children));
/** Put something in an element, in place of what was there. */
export const fill = (el, ...children) => el.replaceChildren(...children.flat(Infinity).filter(Boolean));

/**
 * Keeps a long list up to date: only rows that show something else than before are drawn again. Gives the function that does it,
 * which gets all that each row shows, and `draw` makes an element from that.
 */
export function makeRows (list, draw) {
	let looks = [];
	return rows => {
		const before = looks;
		looks = rows.map(it => JSON.stringify(it));
		rows.forEach((it, i) => {
			if (looks[i] === before[i]) return;
			const row = draw(it);
			if (list.children[i]) list.children[i].replaceWith(row);
			else list.append(row);
		});
		while (list.children.length > rows.length) list.lastChild.remove();
	};
}

/** A picture, or the first letters of a name in its place. */
export function portrait (picture, name, props = {}) {
	const letters = name.split(/\s+/).filter(Boolean).slice(0, 2).map(it => it[0].toUpperCase()).join("");
	return h("span", {class: "portrait", ...props}, picture ? h("img", {src: picture, alt: ""}) : letters || glyph("user"));
}

export const factList = facts => facts.length ? h("dl", {class: "facts"}, facts.map(([label, val]) => h("div", {}, h("dt", {}, label), h("dd", {}, val)))) : null;

/** A name that unfolds. `draw` gives what is in it, once it is shown. */
export function foldable (name, {note = "", draw, isOpen = false, onToggle = () => {}, ...props}) {
	const box = h("details", {class: "foldable", open: isOpen, ...props}, h("summary", {}, icon("open"), h("span", {class: "foldable-name"}, name), note && h("small", {}, note)));
	const fill = () => { if (box.open && box.childElementCount === 1) box.append(h("div", {class: "foldable-body"}, draw())); };
	fill();
	box.addEventListener("toggle", () => { fill(); if (box.open !== isOpen) { isOpen = box.open; onToggle(isOpen); } });
	return box;
}

/** A link to the page of an entry on the site, in a new tab. */
export const linkButton = href => href && h("a", {class: "icon-button", href, target: "_blank", rel: "noopener", title: "Open in FaleriaTools", ariaLabel: "Open in FaleriaTools"}, icon("site"));

/** One of a few: [[id, label]]. `key` tells several of them on a page apart. */
export const segments = (options, current, pick, {key = "segment"} = {}) => h("div", {class: "segments", role: "tablist"}, options.map(([id, label]) => h("button", {"type": "button", "role": "tab", "ariaSelected": `${id === current}`, "data-key": `${key}/${id}`, "onclick": () => pick(id)}, label)));

/** A search above a list. `onSearch` gets what is typed, in lower case. */
export const searchInput = (placeholder, value, onSearch, props = {}) => h("div", {class: "search"}, icon("search"), h("input", {type: "search", placeholder, ariaLabel: placeholder, value, oninput: evt => onSearch(evt.target.value.trim().toLowerCase()), ...props}));
