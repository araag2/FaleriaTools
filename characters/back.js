import {isTouch} from "../tools/shared/dom.js";

/**
 * On a phone or tablet, Back first closes what covers the page, such as a panel, and only then goes to the page before.
 * For that, each of them has an entry of its own in the history of the browser, which says how many are open there.
 */

/** Functions that close what is open, the last one on top. */
const covers = [];
/** What waits until the browser went back over the entries of what was closed: only then it can go elsewhere. */
let waiting = [];
let isGoingBack = false;

function sync () {
	if (isGoingBack) return;
	const known = history.state?.covers ?? 0;
	for (let i = known; i < covers.length; i++) history.pushState({covers: i + 1}, "");
	isGoingBack = known > covers.length;
	if (isGoingBack) return history.go(covers.length - known);
	const ready = waiting;
	waiting = [];
	for (const fn of ready) fn();
}

addEventListener("popstate", () => {
	if (!isGoingBack) for (const close of covers.splice(history.state?.covers ?? 0).reverse()) close();
	isGoingBack = false;
	sync();
});

/** For something that covers the page at times. `close()` closes it. Gives a function that says whether it is open, as often as one likes. */
export function makeCover (close) {
	return isOpen => {
		const at = covers.indexOf(close);
		if (isOpen === (at >= 0)) return;
		if (!isOpen) covers.splice(at, 1);
		else if (isTouch()) covers.push(close);
		else return;
		sync();
	};
}

/** Go to another page of the app with `fn`. What was open on this one is gone with it. */
export function leave (fn) {
	covers.length = 0;
	waiting.push(fn);
	sync();
}

sync(); // after a reload, nothing is open any more
