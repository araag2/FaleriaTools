import {h} from "../../tools/shared/dom.js";

/** How this device shows encounters. It is the same for all of them, as it depends on the screen and the DM's taste. */

const KEY = "faleria-encounters-screen";
/**
 *   order, log   how wide the columns are, as a share of the page
 *   isLogOpen    {wide, narrow}: where there is little room, the log covers something
 *   style        how a stat block looks: "short", "full" with all texts, or "book"
 *   folder       the one that is open in the list of encounters: "" for all, or null for those in none. `sort` is "changed" or "name"
 *   folders      the paths of all folders, as some can be empty
 *   players      what is shared with the players: {code, ...rules}, see sharing.js
 */
const USUAL = {order: 0.31, log: 0.21, isLogOpen: {wide: true, narrow: false}, style: "short", folder: "", sort: "changed", folders: [], players: null};

function read () {
	try { return {...USUAL, ...JSON.parse(localStorage.getItem(KEY))}; } catch { return {...USUAL}; }
}
export const layout = read();
export function setLayout (more) {
	Object.assign(layout, more);
	try { localStorage.setItem(KEY, JSON.stringify(layout)); } catch { /* it isn't remembered then */ }
}
export const usual = USUAL;

/** Whether the list of encounters was ever open on this device: it is the one of a DM then. Players don't need to see that there are any. */
export function isForDm () {
	try { return localStorage.getItem(KEY) !== null; } catch { return false; }
}

/** One part at a time, as on a phone: the same width as in style.css. */
export const phone = matchMedia("(max-width: 900px)");
/** Whether the log has a column of its own. */
export const wide = matchMedia("(min-width: 1240px)");

const roomNow = () => wide.matches ? "wide" : "narrow";
export const isLogOpen = () => layout.isLogOpen[roomNow()];
export const openLog = is => setLayout({isLogOpen: {...layout.isLogOpen, [roomNow()]: is}});

/**
 * A line between two parts of the page, to drag. `start()` gives what `move(from, by)` needs, which is called with how many pixels it was dragged,
 * and `end()` keeps the result. A double click calls `reset`.
 */
export function makeHandle (label, {start, move, end, reset}) {
	const el = h("div", {class: "handle", role: "separator", tabIndex: 0, ariaOrientation: "vertical", ariaLabel: label, title: `${label}: drag it, or double-click for the usual size`});
	el.onpointerdown = evt => {
		if (evt.button) return;
		evt.preventDefault();
		el.setPointerCapture(evt.pointerId);
		el.classList.add("is-held");
		const from = start();
		el.onpointermove = to => move(from, to.clientX - evt.clientX);
		el.onpointerup = el.onpointercancel = () => {
			el.onpointermove = null;
			el.classList.remove("is-held");
			end();
		};
	};
	el.ondblclick = reset;
	el.onkeydown = evt => {
		const by = {ArrowLeft: -24, ArrowRight: 24}[evt.key];
		if (!by) return;
		evt.preventDefault();
		move(start(), by);
		end();
	};
	return el;
}
