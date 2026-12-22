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
	search: "M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14zM16 16l4 4",
	more: "M6 12h.01M12 12h.01M18 12h.01",
	open: "M9 6l6 6-6 6",
	down: "M6 9l6 6 6-6",
	up: "M6 15l6-6 6 6",
	close: "M6 6l12 12M18 6L6 18",
	remove: "M5 7h14M10 7V4h4v3M7 7l1 13h8l1-13",
	list: "M4 7h16M4 12h16M4 17h10",
	preview: "M2 12s4-7 10-7 10 7 10 7-4 7-10 7S2 12 2 12zM12 9a3 3 0 1 0 0 6 3 3 0 0 0 0-6z",
	link: "M10 14a4 4 0 0 0 6 0l3-3a4 4 0 0 0-6-6l-1 1M14 10a4 4 0 0 0-6 0l-3 3a4 4 0 0 0 6 6l1-1",
	sparkle: "M12 4l2 6 6 2-6 2-2 6-2-6-6-2 6-2z",
	check: "M5 12l5 5 9-10",
	copy: "M9 9h11v11H9zM5 15H4V4h11v1",
	picture: "M4 5h16v14H4zM4 16l5-5 4 4 3-3 4 4M15 9h.01",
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

/** Show a menu next to an element, on the side with room for it. Gives a function that moves it along. */
function placeMenu (menu, anchor) {
	// Inside an open dialog, the menu has to be part of it to be usable
	(anchor.closest("dialog") ?? document.body).append(menu);
	menu.showPopover();
	const place = () => {
		const at = anchor.getBoundingClientRect();
		const isBelow = at.bottom + Math.min(menu.offsetHeight, 300) + 8 < innerHeight || at.top < innerHeight / 2;
		menu.style.maxHeight = `${(isBelow ? innerHeight - at.bottom : at.top) - 16}px`;
		menu.style.left = `${Math.max(8, Math.min(at.left, innerWidth - menu.offsetWidth - 8))}px`;
		menu.style.top = isBelow ? `${at.bottom + 4}px` : `${at.top - menu.offsetHeight - 4}px`;
	};
	place();
	return place;
}

/** A button that opens a menu. `items` gives [label, action] pairs when it opens; null is a separator. */
export function menuButton (content, items, props = {}) {
	const button = h("button", {type: "button", ...props, ariaHasPopup: "menu"}, content);
	button.onclick = evt => {
		evt.preventDefault(); // in the heading of a folded section, a click would also open that
		const menu = h("div", {class: "menu", popover: "auto", role: "menu"}, items().map(it => it
			? h("button", {type: "button", role: "menuitem", class: it[2]?.isDanger ? "danger" : "", onclick: () => { menu.hidePopover(); it[1](); }}, it[0])
			: h("hr")));
		menu.addEventListener("toggle", evt => { if (evt.newState === "closed") menu.remove(); });
		placeMenu(menu, button);
		menu.querySelector("button")?.focus();
	};
	return button;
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

/** Ask something. `buttons` are [value, label, kind] with kind "main" or "danger"; Esc gives null. `content` is anything to show above them. */
export function pAsk ({title, text = "", content = null, buttons, class: className = "question"}) {
	return new Promise(resolve => {
		const dialog = h("dialog", {class: className}, h("form", {method: "dialog"},
			h("h2", {}, title),
			text && h("p", {}, text),
			content,
			h("div", {class: "buttons"}, buttons.map(([value, label, kind = ""]) => h("button", {value, class: `button ${kind}`}, label))),
		));
		dialog.onclose = () => {
			dialog.remove();
			resolve(dialog.returnValue || null);
		};
		// Enter picks the main button, which isn't the first one
		const main = dialog.querySelector(".main, .danger");
		dialog.onkeydown = evt => { if (evt.key === "Enter" && evt.target.matches("input, select")) { evt.preventDefault(); main.click(); } };
		document.body.append(dialog);
		dialog.showModal();
		(content ? dialog.querySelector("input, select") : main)?.focus();
	});
}

/** A labelled input. */
export const labelled = (label, input, props = {}) => h("label", {class: "field", ...props}, h("span", {class: "label"}, label), input);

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
/** A short message at the bottom of the window. `action` is a [label, function] to offer with it. */
export function toast (text, action = null) {
	const el = document.querySelector(".toast") ?? document.body.appendChild(h("div", {class: "toast", role: "status"}));
	const hide = () => el.classList.remove("is-shown");
	el.replaceChildren(text, ...(action ? [h("button", {type: "button", onclick: () => { hide(); action[1](); }}, action[0])] : []));
	el.classList.add("is-shown");
	clearTimeout(toastTimer);
	toastTimer = setTimeout(hide, action ? 8000 : 3500);
}
