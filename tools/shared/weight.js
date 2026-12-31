/**
 * Weights. The books have them in pounds, and so does everything we save. They are shown in lb or kg, as picked on this device.
 * The site does the same in `js/faleria.js`, which can't load modules, and shares what is picked.
 */

/** As Faleria counts, instead of the exact 0.4536: 2 lb. is 0.9 kg. */
const KG_PER_LB = 0.45;
const KEY = "faleria-weight-unit";
/** The event on the window after another unit was picked. */
export const UNIT_PICKED = "faleria-unit-picked";
export const UNITS = [["lb", "lb"], ["kg", "kg"]];

let unit = "lb";
try { if (localStorage.getItem(KEY) === "kg") unit = "kg"; } catch { /* it isn't remembered then */ }

export const getUnit = () => unit;
export function pickUnit (to) {
	unit = to;
	try { localStorage.setItem(KEY, unit); } catch { /* it still works until the page is closed */ }
	dispatchEvent(new Event(UNIT_PICKED));
}

/** Two decimals, or three for what weighs next to nothing, such as a coin. */
const round = val => Number(val.toFixed(val < 0.1 ? 3 : 2));
export const toKg = lbs => round(lbs * KG_PER_LB);
/** With enough decimals to show the same kilograms again. */
export function toPounds (kg) {
	const lbs = kg / KG_PER_LB;
	return Number(lbs.toFixed(lbs < 1 ? 4 : 2));
}

/** A weight in pounds as a number in the picked unit, and as text: "6.5 lb." or "2.95 kg". */
export const weightIn = lbs => unit === "kg" ? toKg(lbs) : round(lbs);
export const weightText = lbs => `${weightIn(lbs)} ${unit === "kg" ? "kg" : "lb."}`;
