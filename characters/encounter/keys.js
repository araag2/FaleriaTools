/** Keys for what happens most in a fight. They work while `el` is on the page, unless something is typed or a panel is open. */

/** `keys` are {n: fn, "ctrl+z": fn, Escape: fn} */
export function listenToKeys (el, keys) {
	const listen = evt => {
		if (!el.isConnected) return document.removeEventListener("keydown", listen);
		if (evt.altKey || evt.repeat || evt.target.closest("input:not([type=checkbox]), textarea, select") || document.querySelector("dialog[open], .menu")) return;
		const key = evt.key.length === 1 ? evt.key.toLowerCase() : evt.key;
		const fn = keys[`${evt.ctrlKey || evt.metaKey ? "ctrl+" : ""}${key}`];
		if (!fn) return;
		evt.preventDefault();
		fn();
	};
	document.addEventListener("keydown", listen);
}
