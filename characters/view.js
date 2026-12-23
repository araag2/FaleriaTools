import {h, icon} from "../tools/shared/dom.js";
import {toText} from "./texts.js";

/** Small parts that the list, the creator and the sheet share. */

/** An icon of the site's icon font, for what shared/dom.js has no line icon for. */
export const glyph = name => h("i", {class: `fas fa-${name} glyph`, ariaHidden: "true"});

/** "+3", with a real minus sign. */
export const signed = value => `${value < 0 ? "−" : "+"}${Math.abs(value)}`;

/** Draw a part of the page again without losing the user's place: what has a `data-key` gets the focus back, with the cursor where it was. */
export function redraw (el, ...children) {
	const active = el.contains(document.activeElement) ? document.activeElement : null;
	const key = active?.dataset.key;
	const cursor = active?.type === "search" ? active.selectionStart : null;
	const {scrollY} = window;
	const scrolled = new Map([...el.querySelectorAll("[data-scroll]")].map(it => [it.dataset.scroll, it.scrollTop]));
	el.replaceChildren(...children.flat(Infinity).filter(Boolean));
	for (const it of el.querySelectorAll("[data-scroll]")) it.scrollTop = scrolled.get(it.dataset.scroll) ?? 0;
	if (window.scrollY !== scrollY) scrollTo(0, scrollY);
	const next = key && el.querySelector(`[data-key="${CSS.escape(key)}"]`);
	next?.focus({preventScroll: true});
	if (cursor != null) next?.setSelectionRange(cursor, cursor);
}

/** A picture, or the first letters of a name in its place. */
export function portrait (picture, name, props = {}) {
	const letters = name.split(/\s+/).filter(Boolean).slice(0, 2).map(it => it[0].toUpperCase()).join("");
	return h("span", {class: "portrait", ...props}, picture ? h("img", {src: picture, alt: ""}) : letters || glyph("user"));
}

export const factList = facts => facts.length ? h("dl", {class: "facts"}, facts.map(([label, val]) => h("div", {}, h("dt", {}, label), h("dd", {}, val)))) : null;

/** A name that unfolds to a text. `entries` are only drawn once they are shown. */
export function foldable (name, {note = "", entries, isOpen = false}) {
	const box = h("details", {class: "foldable", open: isOpen}, h("summary", {}, icon("open"), h("span", {class: "foldable-name"}, name), note && h("small", {}, note)));
	const fill = () => { if (box.open && !box.querySelector(".text")) box.append(toText(entries)); };
	box.addEventListener("toggle", fill);
	fill();
	return box;
}

/** A search above a list. `onSearch` gets what is typed, in lower case. */
export const searchInput = (placeholder, value, onSearch, props = {}) => h("div", {class: "search"}, icon("search"), h("input", {type: "search", placeholder, ariaLabel: placeholder, value, oninput: evt => onSearch(evt.target.value.trim().toLowerCase()), ...props}));
