import {COINS, DAMAGE_TYPES, copyItem, isArmor, isSameSlot, isShield, isWeapon, isWearable, typeOf} from "../model/equipment.js";
import {addItem, changeItem, ownItems, removeItem, setCoins, toggleWorn} from "../model/play.js";
import {areaField, bonusFields, checkField, entriesField, selectField, textField} from "./forms.js";
import {bookShort, pageOf} from "../texts.js";
import {colored} from "../../tools/shared/symbols.js";
import {drawStepper, drawUses} from "./uses.js";
import {entryDetails, entrySubtitle, goBack, showDetails} from "../details.js";
import {glyph} from "../view.js";
import {h, icon, menuButton, toast} from "../../tools/shared/dom.js";
import {showBrowser} from "./browse.js";

/** The inventory: what is worn and carried, coins, and adding, changing and making items. */

const MAX_ATTUNED = 3;

const ICONS = [["shield", isShield], ["shirt", isArmor], ["bow-arrow", it => isWeapon(it) && typeOf(it) === "R"], ["sword", isWeapon], ["flask-round-potion", it => typeOf(it) === "P"], ["scroll", it => typeOf(it) === "SC"], ["ring", it => typeOf(it) === "RG"], ["wand", it => typeOf(it) === "WD"], ["staff", it => it.staff || typeOf(it) === "ST"], ["toolbox", it => ["T", "AT", "GS", "INS"].includes(typeOf(it))], ["sparkles", it => it.wondrous]];
/** What kind of thing it is, in the color of its rarity. */
function drawIcon (item) {
	const el = h("span", {class: "item-icon", title: item.rarity && item.rarity !== "none" ? item.rarity : null}, glyph(ICONS.find(([, test]) => test(item))?.[0] ?? "backpack"));
	return colored(el, "rarity", item.rarity);
}

/* ----- What can be done with an item ----- */

const find = ({sheet}, id) => sheet.items.find(it => it.id === id);
const change = (session, id, fn) => session.change(it => changeItem(it, session.sheet, id, fn));

function remove (session, id) {
	const {name} = find(session, id);
	session.change(it => removeItem(it, session.sheet, id));
	toast(`${name} was removed.`, ["Undo", () => session.undo()]);
}
function setCount (session, id, count) {
	if (count < 1) remove(session, id);
	else change(session, id, it => { it.count = count; });
}
function duplicate (session, id) {
	session.change(it => {
		ownItems(it, session.sheet);
		it.items.push({...structuredClone(it.items.find(item => item.id === id)), id: crypto.randomUUID(), isWorn: false, isAttuned: false});
	});
}
function attune (session, item) {
	change(session, item.id, it => { it.isAttuned = !it.isAttuned; });
	if (!item.isAttuned && session.sheet.load.attuned > MAX_ATTUNED) toast(`That makes ${session.sheet.load.attuned} attuned items. The usual limit is ${MAX_ATTUNED}.`);
}

function wearButton (session, item) {
	const label = isWeapon(item) ? item.isWorn ? "In hand" : "Hold" : item.isWorn ? "Worn" : "Wear";
	return h("button", {"type": "button", "class": "wear", "ariaPressed": `${item.isWorn}`, "data-key": `${item.id}/worn`, "onclick": () => session.change(it => toggleWorn(it, session.sheet, item.id, isSameSlot))}, label);
}
const attuneButton = (session, item) => !!item.reqAttune && h("button", {"type": "button", "class": "wear", "ariaPressed": `${item.isAttuned}`, "title": "It only works while the character is attuned to it", "data-key": `${item.id}/attuned`, "onclick": () => attune(session, item)}, item.isAttuned ? "Attuned" : "Attune");

/* ----- An item in full ----- */

export function showItem (session, id, {isEditing = false} = {}) {
	const state = {isEditing};
	const redraw = () => { goBack(); showItem(session, id, state); };
	const get = () => find(session, id);
	const first = get();
	// Its text and picture are drawn once, as long as nothing in it changes
	let shown = null;
	const text = item => {
		const key = JSON.stringify({...item, count: 0, isWorn: false, isAttuned: false});
		if (shown?.key !== key) shown = {key, content: entryDetails("item", item)};
		return shown.content;
	};
	showDetails({
		title: () => get()?.name ?? "",
		subtitle: () => entrySubtitle("item", get()) || "Your own",
		href: pageOf("item", first),
		draw: () => {
			const item = get();
			if (!item) return null;
			const uses = session.sheet.resources.find(it => it.id === id);
			return [
				h("div", {class: "buttons item-buttons"},
					isWearable(item) && wearButton(session, item),
					attuneButton(session, item),
					drawStepper({value: item.count, key: "item/count", less: () => setCount(session, id, item.count - 1), more: () => setCount(session, id, item.count + 1), labels: ["One less", "One more"]}),
					uses && drawUses(uses, session),
				),
				state.isEditing ? drawForm(session, item) : [text(item), item.note && h("p", {class: "own-note"}, item.note)],
				h("div", {class: "buttons item-buttons"},
					h("button", {type: "button", class: "button", onclick: () => { state.isEditing = !state.isEditing; redraw(); }}, state.isEditing ? "Done" : [icon("edit"), "Edit"]),
					h("button", {type: "button", class: "button", onclick: () => { duplicate(session, id); toast(`${item.name} was duplicated.`); }}, icon("copy"), "Duplicate"),
					h("button", {type: "button", class: "button", onclick: () => remove(session, id)}, icon("remove"), "Remove"),
				),
			];
		},
	});
}

const KINDS = [["", "Something else"], ["M", "Melee weapon"], ["R", "Ranged weapon"], ["LA", "Light armor"], ["MA", "Medium armor"], ["HA", "Heavy armor"], ["S", "Shield"], ["P", "Potion"], ["SC", "Scroll"], ["RG", "Ring"], ["WD", "Wand"]];
const RARITIES = ["none", "common", "uncommon", "rare", "very rare", "legendary", "artifact"].map(it => [it, it === "none" ? "Not magical" : it[0].toUpperCase() + it.slice(1)]);
const PROPERTIES = [["F", "Finesse"], ["L", "Light"], ["H", "Heavy"], ["2H", "Two-handed"], ["V", "Versatile"], ["R", "Reach"], ["T", "Thrown"]];
const RECHARGES = [["dawn", "At dawn"], ["restShort", "After a short rest"], ["restLong", "After a long rest"], [undefined, "Never by itself"]];

function drawForm (session, item) {
	const {id} = item;
	/** The first change makes the items the character's own. */
	const set = fn => (character, val) => changeItem(character, session.sheet, id, it => fn(it, val));
	const put = key => set((it, val) => { if (val || val === 0) it[key] = val; else delete it[key]; });
	const type = typeOf(item);
	const letterOf = it => (it.uid ?? it).split("|")[0];
	const text = (key, label, opts) => textField(session, `item/${key}`, label, item[key], put(key), opts);
	const bonus = Number(`${item.bonusWeapon ?? item.bonusAc ?? 0}`);
	return h("div", {class: "fields"},
		text("name", "Name"),
		selectField(session, "item/type", "Kind", KINDS.some(([kind]) => kind === type) ? KINDS : [[item.type, "As it is"], ...KINDS], KINDS.some(([kind]) => kind === type) ? type : item.type, set((it, val) => {
			it.type = val;
			if (val === "M" || val === "R") Object.assign(it, {weaponCategory: it.weaponCategory ?? "simple", dmg1: it.dmg1 ?? "1d6", dmgType: it.dmgType ?? "S"});
			else if (["LA", "MA", "HA", "S"].includes(val)) it.ac ??= {LA: 11, MA: 13, HA: 16, S: 2}[val];
		})),
		text("weight", "Weight (lb.)", {number: true}),
		selectField(session, "item/rarity", "Rarity", RARITIES, item.rarity ?? "none", put("rarity")),
		isWeapon(item) && [
			text("dmg1", "Damage", {placeholder: "1d8"}),
			selectField(session, "item/dmgType", "Damage type", Object.entries(DAMAGE_TYPES).map(([letter, name]) => [letter, name[0].toUpperCase() + name.slice(1)]), item.dmgType, put("dmgType")),
			selectField(session, "item/weaponCategory", "Proficiency", [["simple", "Simple weapons"], ["martial", "Martial weapons"]], item.weaponCategory, put("weaponCategory")),
			text("range", "Range (ft.)", {placeholder: "20/60"}),
			h("div", {class: "field is-wide checks"}, PROPERTIES.map(([letter, label]) => checkField(session, `item/property/${letter}`, label, (item.property ?? []).some(it => letterOf(it) === letter), set((it, isOn) => { it.property = isOn ? [...it.property ?? [], letter] : it.property.filter(other => letterOf(other) !== letter); })))),
			item.property?.some(it => letterOf(it) === "V") && text("dmg2", "Damage with two hands", {placeholder: "1d10"}),
		],
		(isArmor(item) || isShield(item)) && text("ac", "Armor class", {number: true}),
		(isWeapon(item) || isArmor(item) || isShield(item)) && selectField(session, "item/bonus", "Magic bonus", [0, 1, 2, 3].map(it => [it, it ? `+${it}` : "None"]), bonus, set((it, val) => {
			const key = isWeapon(it) ? "bonusWeapon" : "bonusAc";
			if (val) it[key] = `+${val}`;
			else delete it[key];
		})),
		text("charges", "Charges", {number: true, placeholder: "None"}),
		!!item.charges && selectField(session, "item/recharge", "They come back", RECHARGES, item.recharge, put("recharge")),
		h("div", {class: "field"}, checkField(session, "item/reqAttune", "Needs attunement", item.reqAttune, put("reqAttune"))),
		bonusFields(session, "item/bonuses", item.bonuses, character => { ownItems(character, session.sheet); return character.items.find(it => it.id === id); }),
		entriesField(session, "item/entries", "Description", item.entries, put("entries")),
		areaField(session, "item/note", "Your notes", item.note, put("note"), {rows: 2}),
	);
}

/* ----- Adding ----- */

const FILTERS = [
	["Weapons", isWeapon], ["Armor and shields", it => isArmor(it) || isShield(it)], ["Potions and scrolls", it => ["P", "SC"].includes(typeOf(it))],
	["Adventuring gear and tools", it => ["none", "unknown", undefined].includes(it.rarity) && !isWeapon(it) && !isArmor(it) && !isShield(it)], ["Magic items", it => it.rarity && !["none", "unknown"].includes(it.rarity)],
];

function makeOwn (session) {
	const item = {id: crypto.randomUUID(), ref: null, name: "New item", count: 1, isWorn: false, isAttuned: false, type: "", rarity: "none", entries: []};
	session.change(it => addItem(it, session.sheet, item));
	showItem(session, item.id, {isEditing: true});
}

export function addItems (session) {
	if (!session.books.isLoaded("item")) return toast("The items are still loading. Try again in a moment.");
	showBrowser({
		title: "Add items",
		kind: "item",
		getList: opts => session.books.list("item", opts),
		filters: FILTERS,
		drawInfo: ent => [ent.rarity && ent.rarity !== "none" && colored(h("span", {class: "rarity"}, ent.rarity), "rarity", ent.rarity), h("span", {class: "book"}, bookShort(ent.source))],
		add: ent => session.change(it => addItem(it, session.sheet, copyItem(ent))),
		top: h("button", {type: "button", class: "button", onclick: () => { goBack(); makeOwn(session); }}, icon("edit"), "Make your own item"),
	});
}

/* ----- The cards ----- */

const isLoading = ({books, character}) => !books.isLoaded("item") && !character.items;
const loading = () => h("p", {class: "hint"}, "Loading the items...");
const addButton = session => h("button", {type: "button", class: "text-button", onclick: () => addItems(session)}, icon("add"), "Add items");

const noteOf = ({count, weight, note}, isWithCount = false) => [isWithCount && count > 1 && `× ${count}`, weight && `${Math.round(weight * count * 100) / 100} lb.`, note && note.split("\n")[0]].filter(Boolean).join(" · ");

function drawItem (session, item) {
	const uses = session.sheet.resources.find(it => it.id === item.id);
	return h("div", {class: "line item"},
		h("button", {type: "button", class: "line-main", onclick: () => showItem(session, item.id)}, drawIcon(item), h("span", {class: "line-name"}, item.name, h("small", {}, noteOf(item, isWearable(item))))),
		uses && drawUses(uses, session),
		attuneButton(session, item),
		isWearable(item)
			? wearButton(session, item)
			: drawStepper({value: item.count, key: `${item.id}/count`, less: () => setCount(session, item.id, item.count - 1), more: () => setCount(session, item.id, item.count + 1), labels: ["Use or remove one", "One more"]}),
		menuButton(icon("more"), () => [
			["Edit", () => showItem(session, item.id, {isEditing: true})],
			["Duplicate", () => duplicate(session, item.id)],
			!!pageOf("item", item) && ["Open in FaleriaTools", () => window.open(pageOf("item", item), "_blank", "noopener")],
			null,
			["Remove", () => remove(session, item.id), {isDanger: true}],
		], {class: "icon-button", title: "More", ariaLabel: `More for ${item.name}`}),
	);
}

export const inventory = {
	title: "Inventory",
	drawActions: addButton,
	draw: session => {
		if (isLoading(session)) return loading();
		const {items} = session.sheet;
		const group = (title, list) => !!list.length && h("div", {class: "part"}, h("h3", {}, title), list.map(it => drawItem(session, it)));
		const worn = items.filter(it => it.isWorn && isWearable(it));
		const rest = items.filter(it => !worn.includes(it));
		return items.length
			? [group("Worn and in hand", worn), group("Weapons, armor and magic", rest.filter(isWearable)), group("Everything else", rest.filter(it => !isWearable(it)))]
			: h("p", {class: "hint"}, "Nothing yet.");
	},
};

/** For the Main tab: what is worn, and the rest by name. */
export const items = {
	title: "Items",
	drawActions: addButton,
	draw: session => {
		if (isLoading(session)) return loading();
		const all = session.sheet.items;
		const others = all.filter(it => !isWearable(it));
		return [
			all.filter(isWearable).map(it => h("div", {class: "line"}, h("button", {type: "button", class: "line-main", onclick: () => showItem(session, it.id)}, drawIcon(it), h("span", {class: "line-name"}, it.name, it.count > 1 && h("small", {}, `× ${it.count}`))), attuneButton(session, it), wearButton(session, it))),
			!!others.length && h("div", {class: "names"}, others.map(it => h("button", {type: "button", onclick: () => showItem(session, it.id)}, it.name, it.count > 1 && h("small", {}, `× ${it.count}`)))),
			!all.length && h("p", {class: "hint"}, "Nothing yet."),
		];
	},
};

const COIN_NAMES = {pp: "Platinum", gp: "Gold", ep: "Electrum", sp: "Silver", cp: "Copper"};
export const coins = {
	title: "Coins",
	draw: session => [
		h("div", {class: "coin-fields"}, COINS.map(([id]) => h("label", {class: `coin is-${id}`}, h("span", {}, glyph("coins"), COIN_NAMES[id]), h("input", {
			"type": "text", "value": `${session.sheet.coins[id] ?? 0}`, "data-key": `coins/${id}`, "autocomplete": "off", "onfocus": evt => evt.target.select(), "onchange": evt => session.change(it => setCoins(it, session.sheet, id, evt.target.value)),
		})))),
		h("p", {class: "hint"}, "Type +5 or −5 to add or take away."),
	],
};

export const load = {
	title: "Load",
	draw: ({sheet}) => {
		const {weight, max, attuned} = sheet.load;
		const bar = h("div", {class: `load-bar ${weight > max ? "is-over" : ""}`}, h("span"));
		bar.style.setProperty("--share", Math.min(1, max ? weight / max : 0));
		return [
			h("p", {}, h("b", {}, weight), ` of ${max} lb. carried`), bar,
			h("p", {}, h("b", {}, attuned), ` of ${MAX_ATTUNED} items attuned`),
		];
	},
};
