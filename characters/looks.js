import {colored, symbol} from "../tools/shared/symbols.js";
import {foldable, glyph} from "./view.js";
import {h} from "../tools/shared/dom.js";

/** The colors and icons that a player can give to cards, tabs, features and items. Only their names are stored, so that they are as easy to read in the dark. */

/** [id, label, hue, strength]: see `.has-color` in style.css. */
const COLORS = [
	["red", "Red", 25, 0.16],
	["orange", "Orange", 50, 0.13],
	["gold", "Gold", 85, 0.11],
	["green", "Green", 148, 0.11],
	["teal", "Teal", 188, 0.08],
	["blue", "Blue", 250, 0.13],
	["violet", "Violet", 295, 0.14],
	["pink", "Pink", 350, 0.14],
	["brown", "Brown", 55, 0.06],
	["grey", "Grey", 260, 0.015],
];

const SIGNS = [
	"swords", "sword", "shield-halved", "bow-arrow", "axe", "hammer", "helmet-battle", "hand-fist", "person-running", "dragon",
	"wand-sparkles", "hat-wizard", "book-sparkles", "sparkles", "staff", "fire", "snowflake", "bolt", "droplet", "tornado",
	"sun", "moon", "star", "leaf", "tree", "clover", "mountain", "campfire", "campground", "paw",
	"heart", "skull", "skull-crossbones", "ghost", "spider", "crow", "cat", "dog", "fish", "horse",
	"coins", "gem", "ring", "crown", "key", "lock", "treasure-chest", "sack", "backpack", "flask",
	"book", "scroll", "feather", "note-sticky", "bookmark", "list", "check", "pen", "address-card", "lightbulb",
	"map", "compass", "flag", "house", "tent", "chess-rook", "ship", "anchor", "users", "user",
	"beer-mug-empty", "wine-bottle", "bread-slice", "candle-holder", "music", "mask", "hood-cloak", "eye", "bell", "shoe-prints",
	"cross", "ankh", "hands-praying", "scale-balanced", "bomb", "dice-d20", "gear", "clock", "hourglass-half",
];

/** Give an element a color of the player: its titles, buttons and marks have it then. Without one, it is as usual. */
export function paint (el, id) {
	const [, , hue, strength] = COLORS.find(it => it[0] === id) ?? [];
	el.classList.toggle("has-color", hue !== undefined);
	el.style.setProperty("--hue", hue ?? "");
	el.style.setProperty("--strength", strength ?? "");
	return el;
}

/** A chip for a condition, an effect or a tag of an encounter, in its own color. `notes` are added to its title, and `more` comes after its name. */
export function effectChip (tag, {kind, sign, name, color, isHeld}, {notes = [], ...props} = {}, ...more) {
	const el = h(tag, {class: `effect is-${kind}`, title: [isHeld ? `Concentrating on ${name}` : name, ...notes].filter(Boolean).join(" · "), ...props},
		isHeld ? symbol("use", "concentration") : kind === "condition" && symbol("condition", sign),
		name,
		more,
	);
	if (kind === "tag") return paint(el, color);
	return isHeld ? colored(el, "use", "concentration") : colored(el, "condition", sign);
}

/** An icon that a player picked. A character file can come from someone else, so only those that can be picked count. */
export const ownGlyph = sign => SIGNS.includes(sign) ? glyph(sign) : null;
/** Those of the usual tabs are among them. */
export const tabGlyph = ({sign}) => ownGlyph(sign) ?? glyph("star");

/** Pick a color: `pick` gets its id, or "" for the usual one. `label` can be left out where it is clear. */
export const colorField = (label, value, pick) => h("div", {class: "field is-wide"},
	!!label && h("span", {class: "label"}, label),
	h("div", {class: "swatches"}, [["", "As usual"], ...COLORS].map(([id, name]) => paint(h("button", {
		"type": "button", "class": `swatch ${id ? "" : "is-usual"}`, "title": name, "ariaLabel": name, "ariaPressed": `${id === (value ?? "")}`, "data-key": `color/${id}`, "onclick": () => pick(id),
	}), id))),
);

/** Pick an icon: `pick` gets its name, or "" for `none`. */
export const signField = (label, value, pick, {none = "None"} = {}) => h("div", {class: "field is-wide"},
	h("span", {class: "label"}, label),
	h("div", {"class": "signs", "data-scroll": "signs"},
		h("button", {"type": "button", "class": "sign-none", "ariaPressed": `${!value}`, "data-key": "sign/", "onclick": () => pick("")}, none),
		SIGNS.map(id => h("button", {"type": "button", "title": id.replaceAll("-", " "), "ariaLabel": id.replaceAll("-", " "), "ariaPressed": `${id === value}`, "data-key": `sign/${id}`, "onclick": () => pick(id)}, glyph(id))),
	),
);

/** Both, folded away, for what has a {sign, color} of its own. `set(key, value)` stores one. */
export const lookFields = ({ui}, {sign, color}, set, {none} = {}) => foldable("Icon and color", {
	class: "foldable field is-wide",
	isOpen: !!ui.isLookOpen,
	onToggle: is => { ui.isLookOpen = is; },
	draw: () => [signField("Icon", sign, val => set("sign", val), {none}), colorField("Color", color, val => set("color", val))],
});
