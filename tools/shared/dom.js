import {toKg, toPounds} from "./weight.js";

/** Small helpers to build the page: elements, icons, menus, questions and short messages. */

/** An element: h("button", {class: "main", onclick: save}, "Save"). Children can be text, elements, lists, or nothing. */
export function h (tag, props = {}, ...children) {
	const el = document.createElement(tag);
	for (const [k, v] of Object.entries(props)) {
		if (v == null) continue;
		if (k !== "list" && k in el) el[k] = v;
		else if (v !== false) el.setAttribute(k === "class" ? "class" : k, v === true ? "" : v);
	}
	el.append(...children.flat(Infinity).filter(it => it != null && it !== false));
	return el;
}

const ICONS = {
	add: "M12 5v14M5 12h14",
	less: "M5 12h14",
	search: "M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14zM16 16l4 4",
	more: "M6 12h.01M12 12h.01M18 12h.01",
	open: "M9 6l6 6-6 6",
	down: "M6 9l6 6 6-6",
	up: "M6 15l6-6 6 6",
	close: "M6 6l12 12M18 6L6 18",
	remove: "M5 7h14M10 7V4h4v3M7 7l1 13h8l1-13",
	list: "M4 7h16M4 12h16M4 17h10",
	link: "M10 14a4 4 0 0 0 6 0l3-3a4 4 0 0 0-6-6l-1 1M14 10a4 4 0 0 0-6 0l-3 3a4 4 0 0 0 6 6l1-1",
	sparkle: "M12 4l2 6 6 2-6 2-2 6-2-6-6-2 6-2z",
	check: "M5 12l5 5 9-10",
	copy: "M9 9h11v11H9zM5 15H4V4h11v1",
	picture: "M4 5h16v14H4zM4 16l5-5 4 4 3-3 4 4M15 9h.01",
	pane: "M4 5h16v14H4zM14 5v14",
	books: "M4 5h5v14H4zM9 5h5v14H9zM14.5 6l4.5-1 2.5 13-4.5 1z",
	back: "M15 6l-6 6 6 6",
	shown: "M2 12s4-7 10-7 10 7 10 7-4 7-10 7S2 12 2 12zM12 9a3 3 0 1 0 0 6 3 3 0 0 0 0-6z",
	hidden: "M4 4l16 16M10 5.2A10 10 0 0 1 12 5c6 0 10 7 10 7a18 18 0 0 1-3 3.6M6 7.2A17 17 0 0 0 2 12s4 7 10 7a10 10 0 0 0 4.4-1M10 10a3 3 0 0 0 4 4",
	filter: "M4 6h16M7 12h10M10 18h4",
	file: "M6 3h8l4 4v14H6zM14 3v4h4",
	star: "M12 4l2.4 5.1 5.6.7-4.1 3.8 1.1 5.5-5-2.8-5 2.8 1.1-5.5L4 9.8l5.6-.7z",
	sun: "M12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8zM12 2.5V5M12 19v2.5M2.5 12H5M19 12h2.5M5.3 5.3L7 7M17 17l1.7 1.7M5.3 18.7L7 17M17 7l1.7-1.7",
	moon: "M20 14.5A8.5 8.5 0 1 1 9.5 4 6.8 6.8 0 0 0 20 14.5z",
	site: "M14 4h6v6M20 4l-9 9M10 5H5v14h14v-5",
	edit: "M4 20l1-4L16 5l3 3L8 19zM14 7l3 3",
	undo: "M9 7L4 12l5 5M4 12h10a5 5 0 0 1 0 10h-1",
};

export function icon (name) {
	const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
	svg.setAttribute("viewBox", "0 0 24 24");
	svg.setAttribute("class", "icon");
	svg.setAttribute("aria-hidden", "true");
	svg.innerHTML = `<path d="${ICONS[name]}"/>`;
	return svg;
}

/** A button with only an icon; `label` is its tooltip and what screen readers say. */
export const iconButton = (name, label, onclick, props = {}) => h("button", {type: "button", class: "icon-button", title: label, ariaLabel: label, onclick, ...props}, icon(name));

/** Fingers instead of a mouse: a phone or tablet, where typing opens a keyboard on the screen. The same as in base.css. */
export const isTouch = () => matchMedia("(pointer: coarse)").matches;

/** Show a popover, such as a menu, next to an element, on the side with room for it. Gives a function that moves it along. `anchor` can also be a function that finds the element, for one that is drawn again. */
export function placeMenu (menu, anchor) {
	const find = typeof anchor === "function" ? anchor : () => anchor;
	// Inside an open dialog, the menu has to be part of it to be usable
	(find().closest("dialog") ?? document.body).append(menu);
	menu.showPopover();
	const place = () => {
		const el = find();
		if (!el?.isConnected) return; // the page was drawn again: it stays where it is
		const at = el.getBoundingClientRect();
		// What the keyboard of a phone leaves of the window
		const {offsetTop: top, height} = visualViewport;
		const bottom = top + height;
		const isBelow = at.bottom + Math.min(menu.offsetHeight, 300) + 8 < bottom || at.top < top + height / 2;
		const end = Math.min(at.top, bottom);
		menu.style.maxHeight = `${(isBelow ? bottom - at.bottom : end - top) - 16}px`;
		// The page is as wide as its body: next to that is the scrollbar
		menu.style.left = `${Math.max(8, Math.min(at.left, document.body.offsetWidth - menu.offsetWidth - 8))}px`;
		menu.style.top = isBelow ? `${at.bottom + 4}px` : `${end - menu.offsetHeight - 4}px`;
	};
	const onResize = () => menu.isConnected ? place() : visualViewport.removeEventListener("resize", onResize);
	visualViewport.addEventListener("resize", onResize);
	place();
	return place;
}

/**
 * A button that opens a menu. `items` gives [label, action, {isDanger, isCurrent}] when it opens; null is a separator, and false is left out.
 * With a list of items as the action, the menu shows those instead.
 */
export function menuButton (content, items, props = {}) {
	const button = h("button", {type: "button", ...props, ariaHasPopup: "menu"}, content);
	button.onclick = evt => {
		evt.preventDefault(); // in the heading of a folded section, a click would also open that
		const menu = h("div", {class: "menu", popover: "auto", role: "menu"});
		const item = (label, onclick, {isDanger, isCurrent, isBack} = {}) => h("button", {type: "button", role: "menuitem", class: isDanger ? "danger" : isBack ? "menu-back" : "", ariaCurrent: isCurrent ? "true" : null, onclick}, label);
		const fill = (list, back = null) => {
			menu.replaceChildren(
				...(back ? [item([icon("back"), back], () => { fill(items()); place(); }, {isBack: true}), h("hr")] : []),
				...list.filter(it => it !== false).map(it => {
					if (!it) return h("hr");
					const [label, action, opts] = it;
					return Array.isArray(action)
						? item([h("span", {class: "menu-more"}, label), icon("open")], () => { fill(action, label); place(); }, {...opts, isMore: true})
						: item(label, () => { menu.hidePopover(); action(); }, opts);
				}),
			);
			menu.scrollTop = 0;
		};
		fill(items());
		menu.addEventListener("toggle", evt => { if (evt.newState === "closed") menu.remove(); });
		menu.addEventListener("keydown", evt => {
			const step = {ArrowDown: 1, ArrowUp: -1}[evt.key];
			if (!step) return;
			evt.preventDefault();
			const all = [...menu.querySelectorAll("button")];
			all.at((all.indexOf(document.activeElement) + step + all.length) % all.length).focus();
		});
		const place = placeMenu(menu, button);
		(menu.querySelector("[aria-current]") ?? menu.querySelector("button"))?.focus();
	};
	return button;
}

/** The element that a bubble was closed at last, and when. */
let closed = {};
/**
 * A small box next to an element, for a quick question or choice. A click anywhere else closes it, or Esc.
 * `draw(close, again)` gives what is in it: `again()` draws that once more.
 */
export function bubble (anchor, draw, {class: className = ""} = {}) {
	// A click on what opened it closes it: by now, that already happened
	const key = anchor.dataset.key ?? anchor;
	if (closed.key === key && performance.now() - closed.at < 400) return;
	const el = h("div", {class: `menu bubble ${className}`, popover: "auto", role: "dialog"});
	let isDone = false;
	const close = () => {
		isDone = true;
		if (el.isConnected) el.hidePopover();
	};
	const fill = () => el.replaceChildren(...[draw(close, () => { fill(); place(); })].flat(Infinity).filter(Boolean));
	fill();
	el.addEventListener("toggle", evt => {
		if (evt.newState !== "closed") return;
		if (!isDone) closed = {key, at: performance.now()};
		el.remove();
	});
	const place = placeMenu(el, anchor);
	const first = el.querySelector("input, textarea, button");
	// Below a search is something to tap, which the keyboard would cover
	if (!isTouch() || first?.type !== "search") first?.focus();
}

/**
 * Suggestions below a text input, for a click, the arrow keys or typing. `getItems(typed)` gives [{content, pick, isMore}];
 * `typed` is "" until the user types, so that an input that is already filled in still offers everything.
 * With `isMore`, the suggestions stay open to pick another one.
 */
export function suggest (input, getItems) {
	let menu = null;
	let items = [];
	let active = -1;
	let place = null;
	const onScroll = evt => { if (!menu.contains(evt.target)) place(); };
	const close = () => {
		menu?.remove();
		menu = null;
		document.removeEventListener("scroll", onScroll, {capture: true});
	};
	const pick = i => {
		const item = items[i];
		close();
		item.pick();
		if (item.isMore) open("");
	};
	const setActive = i => {
		menu.children[active]?.classList.remove("is-active");
		active = (i + items.length) % items.length;
		menu.children[active].classList.add("is-active");
		menu.children[active].scrollIntoView({block: "nearest"});
	};
	const open = typed => {
		close();
		items = getItems(typed);
		active = -1;
		if (!items.length) return;
		menu = h("div", {class: "menu suggestions", popover: "manual", role: "listbox"}, items.map((it, i) => h("div", {
			role: "option",
			class: "option",
			onpointerdown: evt => { evt.preventDefault(); pick(i); }, // before the input loses the focus
		}, it.content)));
		menu.style.minWidth = `${input.offsetWidth}px`;
		place = placeMenu(menu, input);
		document.addEventListener("scroll", onScroll, {capture: true, passive: true});
	};
	input.addEventListener("click", () => { if (!menu) open(""); });
	input.addEventListener("input", () => open(input.value.trim()));
	input.addEventListener("blur", close);
	input.addEventListener("keydown", evt => {
		if (evt.key === "ArrowDown" || evt.key === "ArrowUp") {
			evt.preventDefault();
			if (!menu) open("");
			if (menu) setActive(active + (evt.key === "ArrowDown" ? 1 : active < 0 ? 0 : -1));
		} else if (evt.key === "Enter" && menu && active >= 0) {
			evt.preventDefault();
			evt.stopImmediatePropagation(); // the input's own Enter would use what was typed
			pick(active);
		} else if (evt.key === "Escape" && menu) {
			evt.preventDefault();
			close();
		}
	});
	return input;
}

/**
 * Ask something. `buttons` are [value, label, kind] with kind "main" or "danger"; Esc gives null. `content` is anything to show above them.
 * `check` gives what is wrong with what was filled in, or "": the question then stays open.
 */
export function pAsk ({title, text = "", content = null, buttons, class: className = "question", check = () => ""}) {
	return new Promise(resolve => {
		const problem = h("p", {class: "is-problem", role: "alert", hidden: true});
		const form = h("form", {method: "dialog"},
			h("h2", {}, title),
			text && h("p", {}, text),
			content,
			problem,
			h("div", {class: "buttons"}, buttons.map(([value, label, kind = ""]) => h("button", {value, class: `button ${kind}`}, label))),
		);
		form.onsubmit = evt => {
			const txt = evt.submitter?.value ? check() : "";
			problem.textContent = txt;
			problem.hidden = !txt;
			if (txt) evt.preventDefault();
		};
		const dialog = h("dialog", {class: className}, form);
		dialog.onclose = () => {
			dialog.remove();
			resolve(dialog.returnValue || null);
		};
		// Enter picks the main button, which isn't the first one
		const main = dialog.querySelector(".main, .danger");
		dialog.onkeydown = evt => { if (evt.key === "Enter" && evt.target.matches("input, select")) { evt.preventDefault(); main.click(); } };
		document.body.append(dialog);
		dialog.showModal();
		(content ? dialog.querySelector("input:not([hidden]), select, textarea") : main)?.focus();
	});
}

/** The short name of a book in its color. The styles keep it readable on a light or dark background. */
export function bookTag (short, color, {class: className, ...props}) {
	const el = h("span", {class: `book-tag ${className}`, ...props}, short);
	if (color) el.style.setProperty("--book", color);
	return el;
}

/** Show an unexpected error in the browser's console. */
export const logError = e => setTimeout(() => { throw e; });

/** A labelled input. */
export const labelled = (label, input, props = {}) => h("label", {class: "field", ...props}, h("span", {class: "label"}, label), input);

/**
 * A weight in pounds, with a box for lb and one for kg: what is typed in one shows up in the other. Both are text.
 * `onType` gets it in pounds, or just as it was typed if that isn't a number.
 */
export function weightBoxes (lbs, onType, {key = null} = {}) {
	const convert = (txt, fn) => /^(\d+\.?\d*|\.\d+)$/.test(txt) ? `${fn(Number(txt))}` : "";
	const box = (unit, value, onText) => h("input", {"type": "text", value, "inputMode": "decimal", "autocomplete": "off", "ariaLabel": `Weight in ${unit}`, "data-key": key && `${key}/${unit}`, "oninput": evt => onText(evt.target.value.trim().replace(",", "."))});
	const lb = box("lb", lbs, txt => {
		kg.value = convert(txt, toKg);
		onType(txt);
	});
	const kg = box("kg", convert(lbs, toKg), txt => {
		lb.value = convert(txt, toPounds);
		onType(lb.value || txt);
	});
	return h("div", {class: "weight-boxes"}, h("label", {}, lb, "lb"), h("label", {}, kg, "kg"));
}

/** Ask for one line of text; null if there is none. */
export async function pAskText ({title, text, label, value = "", placeholder = "", yes = "OK"}) {
	const input = h("input", {type: "text", value, placeholder});
	const answer = await pAsk({title, text, content: labelled(label, input), buttons: [["", "Cancel"], ["yes", yes, "main"]]});
	return answer ? input.value.trim() : null;
}

export const pConfirm = async ({title, text, yes = "OK", isDanger = false}) =>
	await pAsk({title, text, buttons: [["", "Cancel"], ["yes", yes, isDanger ? "danger" : "main"]]}) === "yes";

export const pTell = (title, text) => pAsk({title, text, buttons: [["ok", "OK", "main"]]});

let toastTimer;
export const hideToast = () => document.querySelector(".toast")?.classList.remove("is-shown");
/** A short message at the bottom of the window. `actions` are [label, function] to offer with it. */
export function toast (text, ...actions) {
	actions = actions.filter(Boolean);
	const el = document.querySelector(".toast") ?? document.body.appendChild(h("div", {class: "toast", role: "status"}));
	el.replaceChildren(text, ...actions.map(([label, fn]) => h("button", {type: "button", onclick: () => { hideToast(); fn(); }}, label)));
	el.classList.add("is-shown");
	clearTimeout(toastTimer);
	toastTimer = setTimeout(hideToast, actions.length ? 8000 : 3500);
}
