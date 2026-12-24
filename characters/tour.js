import {glyph} from "./view.js";
import {h, icon, iconButton, placeMenu} from "../tools/shared/dom.js";
import {TOURS} from "./tours.js";
import {makeCover} from "./back.js";

/**
 * Tours: a box goes from one part of the page to the next and says what it is for. The page can be used meanwhile, so that players can try what it says.
 * A page offers its tour once on each device, and "How it works" has them all.
 */

const KEY = "faleria-characters-tours";
function read () {
	try { return JSON.parse(localStorage.getItem(KEY)) ?? {}; } catch { return {}; }
}
/** The tours that were taken or turned down, by their id. */
const seen = read();
function setSeen (id) {
	seen[id] = true;
	try { localStorage.setItem(KEY, JSON.stringify(seen)); } catch { /* it is offered again then */ }
}

/** The tour that is on: {id, step, box, ring, place}. */
let tour = null;
const cover = makeCover(() => endTour());

const find = ({at}) => [...document.querySelectorAll(`[data-tour="${at}"]`)].find(it => it.checkVisibility());
/** The steps that have something to point at. The one that is shown stays, even if what it was about is gone. */
const stepsNow = () => TOURS[tour.id].filter(it => it === tour.step || find(it));

/** Put the ring and the box where the element of the step is now. */
function follow () {
	if (!tour) return;
	const {step, ring, place} = tour;
	const el = find(step);
	ring.hidden = !el;
	if (!el) return;
	const {left, top, width, height} = el.getBoundingClientRect();
	Object.assign(ring.style, {left: `${left - 4}px`, top: `${top - 4}px`, width: `${width + 8}px`, height: `${height + 8}px`});
	place();
}

function show (step) {
	tour.step = step;
	const steps = stepsNow();
	const at = steps.indexOf(step);
	const [before, after] = [steps[at - 1], steps[at + 1]];
	const next = h("button", {type: "button", class: "button main", onclick: () => after ? show(after) : endTour()}, after ? "Next" : "Done");
	tour.box.replaceChildren(
		h("header", {}, h("strong", {}, step.title), iconButton("close", "End the tour", endTour)),
		h("p", {}, step.text),
		h("footer", {},
			h("span", {class: "hint"}, `${at + 1} of ${steps.length}`),
			before && h("button", {type: "button", class: "text-button", onclick: () => show(before)}, icon("back"), "Back"),
			next,
		),
	);
	find(step)?.scrollIntoView({block: "center"});
	follow();
	next.focus({preventScroll: true});
}

const onKey = evt => { if (evt.key === "Escape" && !document.querySelector("dialog[open]")) endTour(); };

/** Start a tour of the page that is open. */
export function startTour (id) {
	endTour();
	setSeen(id);
	const first = TOURS[id].find(find);
	if (!first) return;
	const box = h("div", {class: "menu bubble tour", popover: "manual", role: "dialog", ariaLabel: "Tour"});
	const ring = h("div", {class: "tour-ring", ariaHidden: "true"});
	document.body.append(ring);
	tour = {id, step: first, box, ring};
	tour.place = placeMenu(box, () => tour && find(tour.step));
	cover(true);
	addEventListener("scroll", follow, {capture: true, passive: true});
	addEventListener("resize", follow);
	document.addEventListener("keydown", onKey);
	show(first);
}

export function endTour () {
	if (!tour) return;
	const {box, ring} = tour;
	tour = null;
	box.remove();
	ring.remove();
	removeEventListener("scroll", follow, {capture: true});
	removeEventListener("resize", follow);
	document.removeEventListener("keydown", onKey);
	cover(false);
}

/** After the page was drawn again. */
export const refreshTour = follow;

/** The offer to take a tour, for the top of its page, or null if this device knows it. */
export function offerTour (id) {
	if (seen[id]) return null;
	const el = h("aside", {class: "tour-offer"},
		glyph("signs-post"),
		h("span", {}, "New here? Take a short tour."),
		h("button", {type: "button", class: "button main", onclick: () => { el.remove(); startTour(id); }}, "Show me"),
		iconButton("close", "No thanks", () => { setSeen(id); el.remove(); }),
	);
	return el;
}
