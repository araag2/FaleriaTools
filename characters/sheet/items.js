import {COINS, DAMAGE_TYPES, copyItem, dexterityLimit, isArmor, isShield, isWeapon, isWearable, ownItems, typeOf} from "../model/equipment.js";
import {PLACES, SLOTS, canGoIn, equip, slotsFor, tackPlaceOf, unequip} from "../model/slots.js";
import {addItem, changeItem, removeItem, setCoins} from "../model/play.js";
import {areaField, bonusFields, checkField, entriesField, selectField, textField, weightField} from "./forms.js";
import {bookShort, pageOf} from "../texts.js";
import {lookFields, ownGlyph, paint} from "../looks.js";
import {canWear} from "../model/summons.js";
import {colored} from "../../tools/shared/symbols.js";
import {drawStepper, drawUses} from "../uses.js";
import {entryDetails, entrySubtitle, goBack, showDetails} from "../details.js";
import {drawBar} from "./use.js";
import {glyph, openPage, unitSwitch} from "../view.js";
import {makeDraggable} from "../drag.js";
import {h, icon, menuButton, toast} from "../../tools/shared/dom.js";
import {infuseMenu} from "./infusions.js";
import {markButtons, marksOf} from "./weapons.js";
import {sentence} from "../model/rules.js";
import {showBrowser} from "../browse.js";
import {weightIn, weightText} from "../../tools/shared/weight.js";
import {ARMOR_CATEGORIES, TOOL_CATEGORIES, damageTypesOf, isTool, toolCategoryOf} from "../model/item-kinds.js";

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
	barding: "shield-halved",
	harness: "horse-head",
	saddle: "horse-saddle",
};
const ICONS = [["shield", isShield], ["vest", isArmor], ["bow-arrow", it => isWeapon(it) && typeOf(it) === "R"], ["sword", isWeapon], ["flask-round-potion", it => typeOf(it) === "P"], ["scroll", it => typeOf(it) === "SC"], ["ring", it => typeOf(it) === "RG"], ["wand", it => typeOf(it) === "WD"], ["staff", it => it.staff || typeOf(it) === "ST"], ["toolbox", it => ["T", "AT", "GS", "INS"].includes(typeOf(it))]];
const signOf = item => ICONS.find(([, test]) => test(item))?.[0] ?? SLOT_SIGNS[tackPlaceOf(item) ?? slotsFor(item)[0]] ?? (item.wondrous ? "sparkles" : "backpack");
/** What kind of thing it is, in the color of its rarity, unless the player picked others. */
export function drawIcon (item) {
	const el = h("span", {class: "item-icon", title: item.rarity && item.rarity !== "none" ? item.rarity : null}, ownGlyph(item.sign) ?? glyph(signOf(item)));
	return item.color ? paint(el, item.color) : colored(el, "rarity", item.rarity);
}

/* ----- What can be done with an item ----- */

/** An item as it is now, with what an infusion adds to it, and as it is by itself, which is what the player changes. */
const find = ({sheet}, id) => sheet.allItems.find(it => it.id === id);
const findOwn = ({sheet}, id) => sheet.rawItems.find(it => it.id === id);
const change = (session, id, fn) => session.change(it => changeItem(it, session.sheet, id, fn));

function remove (session, id) {
	const {name} = find(session, id);
	session.change(it => removeItem(it, session.sheet, id));
	session.offerUndo(`${name} was removed.`);
}
function setCount (session, id, count) {
	if (count < 1) remove(session, id);
	else change(session, id, it => { it.count = count; });
}
function duplicate (session, id) {
	session.change(it => {
		ownItems(it, session.sheet);
		const {slot, wearer, ...item} = structuredClone(it.items.find(own => own.id === id));
		it.items.push({...item, id: crypto.randomUUID(), isWorn: false, isAttuned: false});
	});
}
export function attune (session, item) {
	change(session, item.id, it => { it.isAttuned = !it.isAttuned; });
	const {attuned, maxAttuned} = session.sheet.load;
	if (!item.isAttuned && attuned > maxAttuned) toast(`That makes ${attuned} attuned items. Your limit is ${maxAttuned}.`);
}

/** Without a slot, it goes where it fits. `wearer` is a creature, or null for the character. */
export const putOn = (session, item, slot = null, wearer = null) => session.change(it => equip(it, session.sheet, item.id, slot, wearer));
export const takeOff = (session, item) => session.change(it => unequip(it, session.sheet, item.id));

/** The creatures that can have equipment. */
export const wearersOf = ({character}) => character.state.summons.filter(canWear);
const mountsOf = session => wearersOf(session).filter(it => it.isMount);
/** Saddles and the like are for a mount. */
const canBeEquipped = (session, item) => tackPlaceOf(item) ? !!mountsOf(session).length : isWearable(item) || !!slotsFor(item).length;
function equipButton (session, item) {
	const props = {"class": "wear", "data-key": `${item.id}/worn`};
	const button = (label, onclick, title = null) => h("button", {type: "button", title, onclick, ...props}, label);
	if (item.isWorn) return button(item.wearer ? "Take back" : "Unequip", () => takeOff(session, item));
	if (!tackPlaceOf(item)) return button("Equip", () => putOn(session, item));
	const mounts = mountsOf(session);
	return mounts.length === 1 ? button("Equip", () => putOn(session, item, null, mounts[0]), `Put it on ${mounts[0].name}`) : menuButton("Equip", () => mounts.map(it => [it.name, () => putOn(session, item, null, it)]), props);
}

/** The name of a place, for dragging: "head", or "<creature>/saddle". */
export const placeName = (slot, wearer) => wearer ? `${wearer.id}/${slot}` : slot;
function readPlace (session, name) {
	const at = name.lastIndexOf("/");
	return {slot: name.slice(at + 1), wearer: at < 0 ? null : wearersOf(session).find(it => it.id === name.slice(0, at))};
}
/** What is where: {slot: [items]}. */
export const equipmentOf = ({sheet}, wearer) => wearer ? sheet.gear[wearer.id].slots : sheet.equipment;

/** Let the player drag an item to one of the places of equipment.js, of the character or a creature, to its attunement, or back to the inventory. */
export const dragItem = (el, session, item) => makeDraggable(el, {
	getGhost: () => [drawIcon(item), item.name],
	canDrop: to => {
		if (to === "bag") return item.isWorn;
		if (to === "attune") return !!item.reqAttune && !item.isAttuned && !item.wearer;
		const {slot, wearer} = readPlace(session, to);
		return wearer !== undefined && canGoIn(item, slot, wearer) && !equipmentOf(session, wearer)[slot]?.some(it => it.id === item.id);
	},
	drop: to => {
		if (to === "bag") takeOff(session, item);
		else if (to === "attune") attune(session, item);
		else {
			const {slot, wearer} = readPlace(session, to);
			putOn(session, item, slot, wearer);
		}
	},
});

const attuneButton = (session, item) => !!item.reqAttune && h("button", {"type": "button", "class": "wear", "ariaPressed": `${item.isAttuned}`, "title": "It only works while its wearer is attuned to it", "data-key": `${item.id}/attuned`, "onclick": () => attune(session, item)}, item.isAttuned ? "Attuned" : "Attune");

/* ----- An item in full ----- */

export function showItem (session, id, {isEditing = false} = {}) {
	const state = {isEditing};
	const redraw = () => { goBack(); showItem(session, id, state); };
	const get = () => find(session, id);
	const first = get();
	// Its text and picture are drawn once, as long as nothing in it changes
	let shown = null;
	const text = item => {
		const key = JSON.stringify({...item, count: 0, isWorn: false, isAttuned: false, slot: null, wearer: null, marks: null});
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
					(item.isWorn || canBeEquipped(session, item)) && equipButton(session, item),
					attuneButton(session, item),
					markButtons(session, item),
					drawStepper({value: item.count, key: "item/count", less: () => setCount(session, id, item.count - 1), more: () => setCount(session, id, item.count + 1), labels: ["One less", "One more"]}),
					uses && drawUses(uses, session),
				),
				!!item.infusedWith && h("p", {class: "hint"}, `Infused with ${item.infusedWith}`),
				state.isEditing ? drawForm(session, findOwn(session, id)) : [text(item), item.note && h("p", {class: "own-note"}, item.note)],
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
const RARITIES = ["none", "common", "uncommon", "rare", "very rare", "legendary", "artifact"].map(it => [it, it === "none" ? "Not magical" : sentence(it)]);
const PROPERTIES = [["F", "Finesse"], ["L", "Light"], ["H", "Heavy"], ["2H", "Two-handed"], ["V", "Versatile"], ["R", "Reach"], ["T", "Thrown"]];
const DEXTERITY = [[0, "Not added"], [null, "Added"], ...[1, 2, 3, 4, 5].map(it => [it, `Added, up to +${it}`])];
const RECHARGES = [["dawn", "At dawn"], ["restShort", "After a short rest"], ["restLong", "After a long rest"], [undefined, "Never by itself"]];

/** With one that a custom book made up. */
const withOwn = (options, val) => !val || options.some(([id]) => id === val) ? options : [...options, [val, sentence(val)]];

function drawForm (session, item) {
	const {id} = item;
	/** The first change makes the items the character's own. */
	const set = fn => (character, val) => changeItem(character, session.sheet, id, it => fn(it, val));
	const put = key => set((it, val) => { if (val || val === 0) it[key] = val; else delete it[key]; });
	const type = typeOf(item);
	const letterOf = it => (it.uid ?? it).split("|")[0];
	const others = damageTypesOf(item).slice(1);
	const text = (key, label, opts) => textField(session, `item/${key}`, label, item[key], put(key), opts);
	const bonus = Number(`${item.bonusWeapon ?? item.bonusAc ?? 0}`);
	return h("div", {class: "fields"},
		text("name", "Name"),
		selectField(session, "item/type", "Kind", KINDS.some(([kind]) => kind === type) ? KINDS : [[item.type, "As it is"], ...KINDS], KINDS.some(([kind]) => kind === type) ? type : item.type, set((it, val) => {
			it.type = val;
			if (val === "M" || val === "R") Object.assign(it, {weaponCategory: it.weaponCategory ?? "simple", dmg1: it.dmg1 ?? "1d6", dmgType: it.dmgType ?? "S"});
			else if (["LA", "MA", "HA", "S"].includes(val)) it.ac ??= {LA: 11, MA: 13, HA: 16, S: 2}[val];
			if (val === "LA") it.dexterityMax = 0; // as in the editor: light armor of your own only gets the bonus if you want it to
			else delete it.dexterityMax;
		})),
		weightField(session, "item/weight", "Weight", item.weight, put("weight")),
		selectField(session, "item/rarity", "Rarity", RARITIES, item.rarity ?? "none", put("rarity")),
		isWeapon(item) && [
			text("dmg1", "Damage", {placeholder: "1d8"}),
			selectField(session, "item/dmgType", "Damage type", Object.entries(DAMAGE_TYPES).map(([letter, name]) => [letter, sentence(name)]), item.dmgType, put("dmgType")),
			selectField(session, "item/damageTypes", "Or, as you choose", [["", "Always that"], ...others.length > 1 ? [["more", others.map(it => sentence(DAMAGE_TYPES[it] ?? it)).join(" or ")]] : [], ...Object.entries(DAMAGE_TYPES).map(([letter, name]) => [letter, sentence(name)])], others.length > 1 ? "more" : others[0] ?? "", set((it, val) => { if (val && val !== "more") it.damageTypes = [val]; else if (!val) delete it.damageTypes; })),
			textField(session, "item/ammoType", "Ammunition", item.ammoType?.split("|")[0], put("ammoType"), {placeholder: "Arrow"}),
			selectField(session, "item/weaponCategory", "Proficiency", [["simple", "Simple weapons"], ["martial", "Martial weapons"]], item.weaponCategory, put("weaponCategory")),
			text("range", "Range (ft.)", {placeholder: "20/60"}),
			h("div", {class: "field is-wide checks"}, PROPERTIES.map(([letter, label]) => checkField(session, `item/property/${letter}`, label, (item.property ?? []).some(it => letterOf(it) === letter), set((it, isOn) => { it.property = isOn ? [...it.property ?? [], letter] : it.property.filter(other => letterOf(other) !== letter); })))),
			item.property?.some(it => letterOf(it) === "V") && text("dmg2", "Damage with two hands", {placeholder: "1d10"}),
		],
		(isArmor(item) || isShield(item)) && text("ac", "Armor class", {number: true}),
		isArmor(item) && selectField(session, "item/armorCategory", "Category", [["", "None"], ...withOwn(ARMOR_CATEGORIES, item.armorCategory)], item.armorCategory ?? "", put("armorCategory")),
		isTool(item) && selectField(session, "item/toolCategory", "Category", TOOL_CATEGORIES, toolCategoryOf(item), put("toolCategory")),
		isArmor(item) && selectField(session, "item/dexterityMax", "Dexterity modifier", DEXTERITY, Number.isFinite(dexterityLimit(item)) ? dexterityLimit(item) : null, set((it, val) => { it.dexterityMax = val; })),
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
		lookFields(session, item, (key, val) => session.change(it => put(key)(it, val)), {none: "As usual"}),
	);
}

/* ----- Adding ----- */

const FILTERS = [
	["Weapons", isWeapon], ["Armor and shields", it => isArmor(it) || isShield(it)], ["Potions and scrolls", it => ["P", "SC"].includes(typeOf(it))],
	["For mounts", it => !!tackPlaceOf(it) || typeOf(it) === "TAH"],
	["Adventuring gear and tools", it => ["none", "unknown", undefined].includes(it.rarity) && !isWeapon(it) && !isArmor(it) && !isShield(it)], ["Magic items", it => it.rarity && !["none", "unknown"].includes(it.rarity)],
];

function makeOwn (session) {
	const item = {id: crypto.randomUUID(), ref: null, name: "New item", count: 1, isWorn: false, isAttuned: false, type: "", rarity: "none", entries: []};
	session.change(it => addItem(it, session.sheet, item));
	showItem(session, item.id, {isEditing: true});
}

/** With a `place`, {slot, wearer}, they go there, or to the place they are made for: a saddle isn't barding. */
export function addItems (session, place = null) {
	const put = (character, item) => {
		if (!place) return addItem(character, session.sheet, item);
		ownItems(character, session.sheet);
		character.items.push(item);
		const {slot, wearer} = place;
		const fits = slotsFor(item, wearer);
		equip(character, session.sheet, item.id, slot === "other" || !fits.length || fits.includes(slot) ? slot : null, wearer);
	};
	if (!session.books.isLoaded("item")) return tellLoading();
	showBrowser({
		title: place?.wearer ? `Add items to ${place.wearer.name}` : "Add items",
		kind: "item",
		filter: place?.wearer?.isMount ? "For mounts" : undefined,
		getList: opts => session.books.list("item", opts),
		filters: FILTERS,
		drawInfo: ent => [ent.rarity && ent.rarity !== "none" && colored(h("span", {class: "rarity"}, ent.rarity), "rarity", ent.rarity), h("span", {class: "book"}, bookShort(ent.source))],
		add: ent => session.change(it => put(it, copyItem(ent))),
		top: !place && h("button", {type: "button", class: "button", onclick: () => { goBack(); makeOwn(session); }}, icon("edit"), "Make your own item"),
	});
}

/* ----- The cards ----- */

export const isLoading = ({books, character}) => !books.isLoaded("item") && !character.items;
export const loading = () => h("p", {class: "hint"}, "Loading the items...");
export const tellLoading = () => toast("The items are still loading. Try again in a moment.");
const addButton = session => h("button", {type: "button", class: "text-button", onclick: () => addItems(session)}, icon("add"), "Add items");

const noteOf = (session, item, isWithCount = false) => {
	const {count, weight, note, reqAttune, isAttuned, infusedWith} = item;
	return [isWithCount && count > 1 && `× ${count}`, infusedWith && `Infused with ${infusedWith}`, ...marksOf(session, item), weight && weightText(weight * count), isAttuned ? "Attuned" : reqAttune && "Needs attunement", note && note.split("\n")[0]].filter(Boolean).join(" · ");
};

export function drawItem (session, item) {
	const uses = session.sheet.resources.find(it => it.id === item.id);
	const isGear = canBeEquipped(session, item);
	const wearers = wearersOf(session);
	return dragItem(h("div", {class: "line item"},
		h("button", {type: "button", class: "line-main", onclick: () => showItem(session, item.id)}, drawIcon(item), h("span", {class: "line-name"}, item.name, h("small", {}, noteOf(session, item, isGear)))),
		uses && drawUses(uses, session),
		isGear
			? equipButton(session, item)
			: drawStepper({value: item.count, key: `${item.id}/count`, less: () => setCount(session, item.id, item.count - 1), more: () => setCount(session, item.id, item.count + 1), labels: ["Use or remove one", "One more"]}),
		menuButton(icon("more"), () => [
			["Edit", () => showItem(session, item.id, {isEditing: true})],
			["Duplicate", () => duplicate(session, item.id)],
			...infuseMenu(session, item),
			!!wearers.length && ["Give to", wearers.map(it => [it.name, () => putOn(session, item, null, it)])],
			!!pageOf("item", item) && ["Open in FaleriaTools", () => openPage(pageOf("item", item))],
			null,
			["Remove", () => remove(session, item.id), {isDanger: true}],
		], {class: "icon-button", title: "More", ariaLabel: `More for ${item.name}`}),
	), session, item);
}

/** What isn't worn. What is dragged here is taken off. */
export const inventory = {
	title: "Inventory",
	drawActions: session => [unitSwitch(), addButton(session)],
	draw: session => {
		if (isLoading(session)) return loading();
		const list = session.sheet.items.filter(it => !it.isWorn);
		const group = (title, test) => {
			const some = list.filter(test);
			return !!some.length && h("div", {class: "part"}, h("h3", {}, title), some.map(it => drawItem(session, it)));
		};
		const isUsedUp = it => ["P", "SC"].includes(typeOf(it));
		const isGear = it => canBeEquipped(session, it);
		return h("div", {"class": "bag", "data-drop": "bag"}, list.length
			? [group("To equip", isGear), group("Potions and scrolls", isUsedUp), group("Everything else", it => !isGear(it) && !isUsedUp(it))]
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
/** How much of what can be carried. */
export const drawLoad = ({weight, max}) => h("div", {class: "load"}, h("p", {}, h("b", {}, weightIn(weight)), ` of ${weightText(max)} carried`), drawBar(max ? weight / max : 0, weight > max ? "is-over" : ""));
/** Coins, and how much the character carries. */
export const purse = {
	title: "Coins",
	draw: session => {
		const {coins, load} = session.sheet;
		return [
			h("div", {class: "coin-fields"}, COINS.map(([id]) => h("label", {class: `coin is-${id}`}, h("span", {}, glyph("coins"), COIN_NAMES[id]), h("input", {
				"type": "text", "value": `${coins[id] ?? 0}`, "title": "Type +5 or -5 to add or take away", "data-key": `coins/${id}`, "autocomplete": "off", "onfocus": evt => evt.target.select(), "onchange": evt => session.change(it => setCoins(it, session.sheet, id, evt.target.value)),
			})))),
			drawLoad(load),
		];
	},
};
