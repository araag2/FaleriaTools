import {h, icon} from "./dom.js";

/** Light or dark: as the device has it, until the user picks the other one. The apps share what is picked. */

const KEY = "faleria-theme";
const device = matchMedia("(prefers-color-scheme: dark)");
let picked = null;
try { picked = localStorage.getItem(KEY); } catch { /* it isn't remembered then */ }

export const isDark = () => picked ? picked === "dark" : device.matches;

function apply () { document.documentElement.style.colorScheme = picked ?? ""; }
apply();

function toggle () {
	const isNext = !isDark();
	picked = isNext === device.matches ? null : isNext ? "dark" : "light";
	try {
		if (picked) localStorage.setItem(KEY, picked);
		else localStorage.removeItem(KEY);
	} catch { /* it still works until the page is closed */ }
	apply();
}

/** The button for it. `onChange` is for what doesn't follow the colors by itself. */
export function themeButton (onChange = () => {}) {
	const el = h("button", {type: "button", class: "icon-button", onclick: () => { toggle(); draw(); onChange(); }});
	const draw = () => {
		el.title = el.ariaLabel = isDark() ? "Light mode" : "Dark mode";
		el.replaceChildren(icon(isDark() ? "sun" : "moon"));
	};
	draw();
	return el;
}
