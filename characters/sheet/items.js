import {COINS, DAMAGE_TYPES, MAX_ATTUNED, copyItem, isArmor, isShield, isWeapon, isWearable, typeOf} from "../model/equipment.js";
import {PLACES, SLOTS, canGoIn, equip, slotsFor, unequip} from "../model/slots.js";
import {addItem, changeItem, ownItems, removeItem, setCoins} from "../model/play.js";
import {areaField, bonusFields, checkField, entriesField, selectField, textField} from "./forms.js";
import {bookShort, pageOf} from "../texts.js";
import {colored} from "../../tools/shared/symbols.js";
import {drawStepper, drawUses} from "./uses.js";
import {entryDetails, entrySubtitle, goBack, showDetails} from "../details.js";
import {drawBar} from "./use.js";
import {glyph} from "../view.js";
import {makeDraggable} from "../drag.js";
import {h, icon, menuButton, toast} from "../../tools/shared/dom.js";
import {showBrowser} from "./browse.js";

/** The inventory: what is carried, coins, and adding, changing and making items. What is worn is in equipment.js. */

export const SLOT_SIGNS = {
	head: "helmet-battle",
	eyes: "glasses",
	neck: "medal",
	back: "hood-cloak",
	body: "vest",
	clothes: "shirt",
	wrists: "watch",
	hands: "mitten",
	waist: "grip-lines",
	feet: "boot",
	ring1: "ring",
	ring2: "ring",
	main: "sword",
	off: "shield",
	ready: "swords",
	other: "sack",
};
const ICONS = [["shield", isShield], ["vest", isArmor], ["bow-arrow", it => isWeapon(it) && typeOf(it) === "R"], ["sword", isWeapon], ["flask-round-potion", it => typeOf(it) === "P"], ["scroll", it => typeOf(it) === "SC"], ["ring", it => typeOf(it) === "RG"], ["wand", it => typeOf(it) === "WD"], ["staff", it => it.staff || typeOf(it) === "ST"], ["toolbox", it => ["T", "AT", "GS", "INS"].includes(typeOf(it))]];
const signOf = item => ICONS.find(([, test]) => test(item))?.[0] ?? SLOT_SIGNS[slotsFor(item)[0]] ?? (item.wondrous ? "sparkles" : "backpack");
/** What kind of thing it is, in the color of its rarity. */
export function drawIcon (item) {
	const el = h("span", {class: "item-icon", title: item.rarity && item.rarity !== "none" ? item.rarity : null}, glyph(signOf(item)));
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
		it.items.push({...structuredClone(it.items.find(item => item.id === id)), id: crypto.randomUUID(), isWorn: false, isAttuned: false, slot: undefined});
	});
}
export function attune (session, item) {
	change(session, item.id, it => { it.isAttuned = !it.isAttuned; });
	if (!item.isAttuned && session.sheet.load.attuned > MAX_ATTUNED) toast(`That makes ${session.sheet.load.attuned} attuned items. The usual limit is ${MAX_ATTUNED}.`);
}

/** Without a slot, it goes where it fits. */
export const putOn = (session, item, slot = null) => session.change(it => equip(it, session.sheet, item.id, slot));
export const takeOff = (session, item) => session.change(it => unequip(it, session.sheet, item.id));

const canBeEquipped = item => isWearable(item) || !!slotsFor(item).length;
const equipButton = (session, item) => h("button", {"type": "button", "class": "wear", "data-key": `${item.id}/worn`, "onclick": () => item.isWorn ? takeOff(session, item) : putOn(session, item)}, item.isWorn ? "Unequip" : "Equip");

/** Let the player drag an item to one of the places of equipment.js, to its attunement, or back to the inventory. */
export const dragItem = (el, session, item) => makeDraggable(el, {
	getGhost: () => [drawIcon(item), item.name],
	canDrop: to => to === "bag" ? item.isWorn : to === "attune" ? !!item.reqAttune && !item.isAttuned : canGoIn(item, to) && !session.sheet.equipment[to]?.some(it => it.id === item.id),
	drop: to => {
		if (to === "bag") takeOff(session, item);
		else if (to === "attune") attune(session, item);
		else putOn(session, item, to);
	},
});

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
					canBeEquipped(item) && equipButton(session, item),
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
		selectField(session, "item/place", "Worn on", [["", "Where it fits"], ...PLACES], item.place ?? "", set((it, val) => {
			if (val) it.place = val;
			else delete it.place;
			delete it.slot;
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

export const isLoading = ({books, character}) => !books.isLoaded("item") && !character.items;
export const loading = () => h("p", {class: "hint"}, "Loading the items...");
const addButton = session => h("button", {type: "button", class: "text-button", onclick: () => addItems(session)}, icon("add"), "Add items");

const noteOf = ({count, weight, note, reqAttune, isAttuned}, isWithCount = false) => [isWithCount && count > 1 && `× ${count}`, weight && `${Math.round(weight * count * 100) / 100} lb.`, isAttuned ? "Attuned" : reqAttune && "Needs attunement", note && note.split("\n")[0]].filter(Boolean).join(" · ");

function drawItem (session, item) {
	const uses = session.sheet.resources.find(it => it.id === item.id);
	const isGear = canBeEquipped(item);
	return dragItem(h("div", {class: "line item"},
		h("button", {type: "button", class: "line-main", onclick: () => showItem(session, item.id)}, drawIcon(item), h("span", {class: "line-name"}, item.name, h("small", {}, noteOf(item, isGear)))),
		uses && drawUses(uses, session),
		isGear
			? equipButton(session, item)
			: drawStepper({value: item.count, key: `${item.id}/count`, less: () => setCount(session, item.id, item.count - 1), more: () => setCount(session, item.id, item.count + 1), labels: ["Use or remove one", "One more"]}),
		menuButton(icon("more"), () => [
			["Edit", () => showItem(session, item.id, {isEditing: true})],
			["Duplicate", () => duplicate(session, item.id)],
			!!pageOf("item", item) && ["Open in FaleriaTools", () => window.open(pageOf("item", item), "_blank", "noopener")],
			null,
			["Remove", () => remove(session, item.id), {isDanger: true}],
		], {class: "icon-button", title: "More", ariaLabel: `More for ${item.name}`}),
	), session, item);
}

/** What isn't worn. What is dragged here is taken off. */
export const inventory = {
	title: "Inventory",
	drawActions: addButton,
	draw: session => {
		if (isLoading(session)) return loading();
		const list = session.sheet.items.filter(it => !it.isWorn);
		const group = (title, test) => {
			const some = list.filter(test);
			return !!some.length && h("div", {class: "part"}, h("h3", {}, title), some.map(it => drawItem(session, it)));
		};
		const isUsedUp = it => ["P", "SC"].includes(typeOf(it));
		return h("div", {"class": "bag", "data-drop": "bag"}, list.length
			? [group("To equip", canBeEquipped), group("Potions and scrolls", isUsedUp), group("Everything else", it => !canBeEquipped(it) && !isUsedUp(it))]
			: h("p", {class: "hint"}, session.sheet.items.length ? "Everything is equipped." : "Nothing yet."));
	},
};

/** For the Main tab: what is worn and where, and the rest by name. */
export const items = {
	title: "Items",
	drawActions: addButton,
	draw: session => {
		if (isLoading(session)) return loading();
		const {equipment, items: all} = session.sheet;
		const names = (title, list) => !!list.length && h("div", {class: "part"}, h("h3", {}, title), h("div", {class: "names"}, list.map(it => h("button", {type: "button", onclick: () => showItem(session, it.id)}, it.name, it.count > 1 && h("small", {}, `× ${it.count}`)))));
		return [
			Object.keys(SLOTS).flatMap(slot => (equipment[slot] ?? []).map(it => h("div", {class: "line"},
				h("button", {type: "button", class: "line-main", onclick: () => showItem(session, it.id)}, drawIcon(it), h("span", {class: "line-name"}, it.name, h("small", {}, SLOTS[slot]))),
				attuneButton(session, it),
			))),
			names("In the inventory", all.filter(it => !it.isWorn)),
			!all.length && h("p", {class: "hint"}, "Nothing yet."),
		];
	},
};

const COIN_NAMES = {pp: "Platinum", gp: "Gold", ep: "Electrum", sp: "Silver", cp: "Copper"};
/** Coins, and how much the character carries. */
export const purse = {
	title: "Coins",
	draw: session => {
		const {coins, load: {weight, max}} = session.sheet;
		return [
			h("div", {class: "coin-fields"}, COINS.map(([id]) => h("label", {class: `coin is-${id}`}, h("span", {}, glyph("coins"), COIN_NAMES[id]), h("input", {
				"type": "text", "value": `${coins[id] ?? 0}`, "title": "Type +5 or -5 to add or take away", "data-key": `coins/${id}`, "autocomplete": "off", "onfocus": evt => evt.target.select(), "onchange": evt => session.change(it => setCoins(it, session.sheet, id, evt.target.value)),
			})))),
			h("div", {class: "load"}, h("p", {}, h("b", {}, weight), ` of ${max} lb. carried`), drawBar(max ? weight / max : 0, weight > max ? "is-over" : "")),
		];
	},
};
