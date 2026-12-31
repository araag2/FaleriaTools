import {BUFFS} from "../model/buffs.js";
import {endConcentration} from "../model/lasting.js";
import {TURN, dash, endCombat, movementOf, removeEntry, riddenBy, setMoved, setRound, setSpent, setWayToMove, speedsNow, wayToMove} from "../model/round.js";
import {attack, drawBar, healYourself, use} from "./use.js";
import {canUse, changeItem, enterCombat, leaveForm, leftOf, nextRound, removeItem, spend, startBuff, toggleCondition} from "../model/play.js";
import {POINTS_ID, costOf} from "../model/spellcasting.js";
import {ABILITIES, sentence, spellLevelName} from "../model/rules.js";
import {attacksFor, chargedItems, describeAttack, extraBonusActions, showAttack, spellsFor, standardActions} from "./actions.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {drawIcon, showItem} from "./items.js";
import {glyph, signed} from "../view.js";
import {bubble, h, icon, iconButton, menuButton} from "../../tools/shared/dom.js";
import {checkButton, rollAmount, rollCheck} from "../rolls.js";
import {schoolOf, shortSpell, toPlain, toText} from "../texts.js";
import {showDetails, showEntry, showNumber} from "../details.js";
import {spellMarks, useMark} from "../marks.js";
import {mountsOf, rideOn, summonActs} from "./summons.js";
import {castButton, diceOf} from "./spells.js";
import {drawDice, drawGroup, featuresFor, startFeature, usingNotes} from "./features.js";
import {typeOf} from "../model/equipment.js";
import {describeUses} from "../uses.js";

/** The Combat tab: what the character can do this turn, what is used up, and what happened in each round. */

/* ----- What can be done ----- */

/**
 * One way to use an action and the like. `sign` is an icon, `marks` and `note` are below the name, `open` shows the details,
 * and `button` does it: a [label, function], or an element. Without a function, it can't be done now. `tour` is its name for a tour.
 */
function drawWay ({sign = null, name, marks = null, note = "", open, more = null, button, tour = null}) {
	const [label, onclick] = Array.isArray(button) ? button : [];
	return h("div", {class: "way"},
		h("button", {type: "button", class: "way-main", title: "Read about it", onclick: open}, sign, h("span", {class: "line-name"}, name, h("small", {class: "use-marks"}, marks, note))),
		more,
		label ? h("button", {"type": "button", "class": "way-use", "disabled": !onclick, "data-key": `way/${name}/${label}`, "data-tour": tour, onclick}, label) : button,
	);
}

/** What everyone can do takes little room: an icon with a `short` name. A tap says what it is, and `use` does it. */
const drawAct = unit => ({sign, name, short = name, note, open = null, use: fn}) => h("button", {
	"type": "button",
	"class": "act-tile",
	"title": note,
	"ariaHasPopup": "dialog",
	"data-key": `act/${unit}/${name}`,
	"onclick": evt => bubble(evt.currentTarget, close => [
		h("strong", {}, name),
		h("p", {class: "hint"}, note),
		h("div", {class: "buttons"},
			h("button", {type: "button", class: "button main", onclick: () => { close(); fn(); }}, "Use"),
			!!open && h("button", {type: "button", class: "text-button", onclick: () => { close(); open(); }}, "Read about it"),
		),
	], {class: "act-box"}),
}, drawSign(sign), h("span", {}, short));

/** Several notes in a row, which can be elements. */
const joined = (...notes) => h("span", {}, notes.filter(Boolean).flatMap((it, i) => i ? [" · ", it] : [it]));
const drawHit = ({value, plusDice, mode}) => h("span", {}, h("b", {}, signed(value), plusDice), " to hit", mode && ` with ${mode.toLowerCase()}`);
const drawDamage = (dice, type) => colored(h("b", {class: "damage"}, dice, symbol("damage", type)), "damage", type);

const attackWays = (session, unit) => (unit === "reaction" ? session.sheet.attacks.filter(it => it.kind === "melee" && it.unit === "action") : attacksFor(session, unit))
	.map((it, i) => ({
		tour: !i && unit === "action" && "attack",
		sign: it.item ? drawIcon(it.item) : h("span", {class: "item-icon"}, glyph("hand-fist")),
		name: it.name,
		note: joined(drawHit(it.hit), drawDamage(it.dice, it.damageType), unit === "bonus" && it.asBonus ? it.asBonus : describeAttack(session, {...it, twoHanded: null, times: unit === "action" ? it.times : 1})),
		open: () => showAttack(session, it),
		button: ["Attack", () => attack(session, it.id, {unit})],
	}));

const spellWay = (session, {spell, source}) => {
	const {ent} = spell;
	const short = shortSpell(ent);
	const dice = diceOf(session, spell, source);
	const [save] = ent.savingThrow ?? [];
	return {
		sign: colored(h("span", {class: "spell-school"}, symbol("school", schoolOf(ent))), "school", schoolOf(ent)),
		name: ent.name,
		marks: spellMarks(short, {isWithTime: false}),
		note: joined(
			!!ent.spellAttack?.length && drawHit(source.attack),
			!!save && `DC ${source.dc.value} ${sentence(save)}`,
			!!dice && drawDamage(`${dice.times > 1 ? `${dice.times} × ` : ""}${dice.dice}`, dice.type),
			short.range,
		),
		open: () => showEntry("spell", ent),
		button: castButton(session, spell, source, {class: "way-use"}),
	};
};

function featureWay (session, feature) {
	const {character, sheet} = session;
	const uses = sheet.resources.find(it => it.id === feature.id);
	const isOn = character.state.on.includes(feature.id);
	const isLeaving = !!feature.becomes && !!sheet.form;
	return {
		sign: h("span", {class: "item-icon"}, glyph("star")),
		name: feature.name,
		note: [...usingNotes(session, feature), uses && uses.max !== Infinity && `${leftOf(character, sheet, feature.id)} of ${uses.max} left`, uses && describeUses(uses)].filter(Boolean).join(" · ") || (feature.from === feature.name ? "" : feature.from),
		open: () => showDetails({title: feature.name, subtitle: feature.from, content: toText(feature.entries)}),
		more: drawDice(session, feature),
		button: isLeaving
			? ["End", () => use(session, {unit: "bonus", name: feature.name, note: "ends"}, leaveForm)]
			: [isOn ? "End" : "Use", isOn || canUse(character, sheet, feature) ? () => startFeature(session, feature) : null],
	};
}

/** Drink or read it: one less, and its dice are rolled. */
function useUp (session, item) {
	const [, dice] = /\{@(?:dice|damage) ([^|}]+)/.exec(JSON.stringify(item.entries ?? [])) ?? [];
	const isHealing = !!dice && /regain/i.test(JSON.stringify(item.entries));
	use(session, {unit: "action", name: item.name}, it => {
		if (item.count > 1) changeItem(it, session.sheet, item.id, own => { own.count--; });
		else removeItem(it, session.sheet, item.id);
	});
	if (dice && !session.isRollOff) rollAmount(session, item.name, dice, {actions: isHealing ? [healYourself(session)] : []});
}
const itemWays = session => [
	...session.sheet.items.filter(it => ["P", "SC"].includes(typeOf(it))).map(item => ({item, note: item.count > 1 ? `${item.count} left` : "The last one", label: "Use", fn: () => useUp(session, item)})),
	...chargedItems(session).map(({item, uses}) => {
		const left = leftOf(session.character, session.sheet, item.id);
		return {item, note: `${left} of ${uses.max} charges`, label: "Use", fn: left > 0 ? () => use(session, {unit: "action", name: item.name}, it => spend(it, session.sheet, item.id, 1)) : null};
	}),
].map(({item, note, label, fn}) => ({sign: drawIcon(item), name: item.name, note, open: () => showItem(session, item.id), button: [label, fn]}));

/** What some of the usual actions change by themselves. */
const EFFECTS = {
	Dash: character => dash(character),
	Dodge: character => startBuff(character, {...BUFFS.find(it => it.name === "Dodging"), left: 1}),
};
const drawSign = name => h("span", {class: "item-icon"}, glyph(name));
/** An attack with the other hand is already there as an attack, once there is a weapon in it. */
const isShown = ({sheet}, {name}) => name !== "Two-Weapon Fighting" || !sheet.attacks.some(it => it.unit === "bonus");
const standardActs = (session, unit, all = standardActions(session, unit)) => all.filter(it => isShown(session, it)).map(ent => {
	const [sign, note, short] = SHORT_TEXTS[ent.name] ?? ["circle-small", ""];
	return {sign, name: ent.name, short, note, open: () => showEntry("action", ent), use: () => use(session, {unit, name: ent.name}, EFFECTS[ent.name])};
});
/** An icon, what it does, and a shorter name if it needs one. */
const SHORT_TEXTS = {
	"Dash": ["person-running", "Move as far again"],
	"Disengage": ["person-walking", "No opportunity attacks against you"],
	"Dodge": ["shield-halved", "Attacks against you have disadvantage"],
	"Escape a Grapple": ["link-slash", "Athletics or Acrobatics", "Escape"],
	"Grapple": ["hand-back-fist", "Athletics against theirs"],
	"Help": ["hand-holding", "Give an ally advantage"],
	"Hide": ["hood-cloak", "Stealth"],
	"Ready": ["hourglass-half", "Act later, as a reaction"],
	"Search": ["magnifying-glass", "Perception or Investigation"],
	"Shove": ["hand", "Knock prone or push 5 ft."],
	"Stabilize a Creature": ["staff-snake", "Medicine, DC 10", "Stabilize"],
	"Use an Object": ["flask", "A second one this turn", "Object"],
	"Two-Weapon Fighting": ["swords", "After an attack with a light weapon in each hand", "Off hand"],
};

const FREE = [["Handle an object", "hand", "Draw a weapon, open a door: one each turn", "Object"], ["Drop something", "arrow-down", "What you hold", "Drop"], ["Say something", "comment", "A few words", "Speak"]];
const freeActs = session => FREE.map(([name, sign, note, short]) => ({sign, name, short, note, use: () => use(session, {unit: "other", name})}));
/** What only some can do, depending on the state they are in. */
const freeWays = session => {
	const {state} = session.character;
	return [
		state.conditions.includes("prone") && {sign: drawSign("arrow-up"),
			name: "Stand up",
			note: "Half of your movement",
			button: ["Do it", () => use(session, {unit: "other", name: "Stand up"}, it => {
				toggleCondition(it, "prone");
				setMoved(it, session.sheet, it.state.combat.moved + Math.floor(speedsNow(it, session.sheet).walk.value / 2));
			})]},
		state.concentration && {sign: drawSign("brain-circuit"), name: "Stop concentrating", note: state.concentration, button: ["Do it", () => use(session, {unit: "other", name: "Stop concentrating"}, endConcentration)]},
	].filter(Boolean);
};

const summonWays = session => summonActs(session).map(({creature, part, open, fn}) => ({
	sign: colored(h("span", {class: "item-icon"}, symbol("creature", creature.type ?? "") ?? glyph("sparkles")), "creature", creature.type),
	name: part.name,
	note: joined(creature.name, part.hit != null && drawHit({value: part.hit, plusDice: ""}), part.damage?.map(it => it.type ? drawDamage(it.dice, it.type) : it.dice)),
	open,
	button: ["Use", () => fn(session)],
}));

/**
 * Everything that can be done with one part of the turn, in groups that fold: {id, title, note, ways, acts}, with the number of things as the usual note.
 * Those with `canWait` are folded at first where there is much else.
 */
function groupsFor (session, unit) {
	if (unit === "other") {
		return [
			{id: "summons", title: "Summoned creatures", ways: summonWays(session)},
			{id: "features", title: "Features", ways: featuresFor(session, unit).map(it => featureWay(session, it))},
			{id: "everyone", title: "Everyone can", ways: freeWays(session), acts: freeActs(session)},
		];
	}
	const {character, sheet} = session;
	const {slots, points} = sheet.spellcasting;
	const spells = spellsFor(session, unit);
	const levels = [...new Set(spells.map(it => it.spell.level))].sort((a, b) => a - b);
	/** What is left to cast spells of a level with. */
	const leftFor = level => {
		if (points && level) return `${costOf(level).cost} of ${leftOf(character, sheet, POINTS_ID)} points`;
		return level && slots[level - 1] ? `${slots[level - 1] - (character.state.slots[level] ?? 0)} of ${slots[level - 1]} slots` : null;
	};
	return [
		{id: "attacks", title: unit === "reaction" ? "Opportunity attack" : "Attacks", ways: attackWays(session, unit)},
		{id: "features", title: "Features", ways: featuresFor(session, unit).map(it => featureWay(session, it))},
		...levels.map(level => ({id: `level-${level}`, title: level ? `${spellLevelName(level)} spells` : "Cantrips", note: leftFor(level), ways: spells.filter(it => it.spell.level === level).map(it => spellWay(session, it)), canWait: level > 0})),
		{id: "items", title: "Items", ways: unit === "action" ? itemWays(session) : [], canWait: true},
		...(unit === "bonus" ? extraBonusActions(session).map(([{name}, all]) => ({id: name, title: name, acts: standardActs(session, unit, all)})) : []),
		{id: "everyone", title: "Everyone can", acts: unit === "reaction" ? [{sign: "hourglass-half", name: "Readied action", short: "Readied", note: "What you held back with Ready", use: () => use(session, {unit, name: "Readied action"})}] : standardActs(session, unit)},
	];
}

/* ----- The cards ----- */

const combatOf = session => session.character.state.combat;

/** The part of the turn, as a large button: tap it when it is used in another way, or to get it back. */
function drawToken (session, unit) {
	const isSpent = !!combatOf(session)?.spent[unit];
	return colored(h("button", {
		"type": "button",
		"class": "token",
		"ariaPressed": `${isSpent}`,
		"title": isSpent ? "Give it back" : "Mark it as used",
		"data-key": `token/${unit}`,
		"data-tour": unit === "action" && "turn",
		"onclick": () => session.change(it => { enterCombat(it, session.sheet); setSpent(it, unit, !isSpent); }),
	}, symbol("use", unit), h("strong", {}, TURN[unit]), h("span", {}, isSpent ? "Used" : "Ready")), "use", unit);
}

const MANY = 10; // things to do, from which on some groups are folded at first
function drawWays (session, unit) {
	const groups = groupsFor(session, unit).map(it => ({ways: [], acts: [], ...it})).filter(({ways, acts}) => ways.length || acts.length);
	const isLong = groups.flatMap(it => it.ways).length > MANY;
	return h("div", {"class": "ways", "data-scroll": `ways/${unit}`}, groups.map(({id, title, note, ways, acts, canWait}) => drawGroup(session, `ways/${unit}/${id}`, title, note ?? ways.length + acts.length, () => [
		ways.map(drawWay),
		!!acts.length && h("div", {"class": "acts", "data-tour": "acts"}, acts.map(drawAct(unit))),
	], {isOpen: !(isLong && canWait)})));
}

const partCard = unit => ({drawHead: session => drawToken(session, unit), draw: session => drawWays(session, unit)});
export const turnAction = partCard("action");
export const turnBonus = partCard("bonus");
export const turnReaction = partCard("reaction");

/** How the character moves: on foot, by flying and so on, or riding. Without a choice, only the mark. */
function wayMenu (session) {
	const {character, sheet} = session;
	const speeds = speedsNow(character, sheet);
	const ways = Object.entries(speeds);
	const mounts = mountsOf(session);
	const mount = riddenBy(character);
	const now = wayToMove(character, speeds);
	if (ways.length < 2 && !mounts.length) return useMark("move");
	const label = mount ? `On ${mount.name}${now === "walk" ? "" : `, ${WAYS[now][0].toLowerCase()}`}` : WAYS[now][0];
	return menuButton([useMark("move", {label}), icon("down")], () => [
		...ways.map(([id, {value}]) => [`${WAYS[id][1]}, ${value} ft.`, () => session.change(it => setWayToMove(it, id)), {isCurrent: id === now}]),
		!!mounts.length && null,
		...mounts.filter(it => it !== mount).map(it => [`Ride ${it.name}, ${sheet.gear[it.id].speed.value} ft.`, () => rideOn(session, it)]),
		!!mount && [`Get off ${mount.name}`, () => rideOn(session, null)],
	], {"class": "way-menu", "title": "How you move", "data-key": "round/way"});
}
export const WAYS = {walk: ["Walking", "Walk"], fly: ["Flying", "Fly"], swim: ["Swimming", "Swim"], climb: ["Climbing", "Climb"], burrow: ["Burrowing", "Burrow"]};

function drawMovement (session) {
	const {character, sheet} = session;
	const max = movementOf(character, sheet);
	const moved = Math.min(max, combatOf(session)?.moved ?? 0);
	const move = feet => session.change(it => { enterCombat(it, sheet); setMoved(it, sheet, moved + feet); });
	return h("div", {class: "movement"},
		h("div", {class: "movement-head"}, wayMenu(session), h("span", {}, h("b", {}, `${max - moved} ft.`), ` of ${max} ft. left`)),
		drawBar(max ? (max - moved) / max : 0),
		h("div", {class: "buttons"}, [[-5, "Back 5 ft."], [5, "Move 5 ft."], [10, "10 ft."], [max - moved, "All"]].map(([feet, label]) => h("button", {"type": "button", "class": "button", "disabled": feet < 0 ? !moved : !(max - moved), "data-key": `move/${label}`, "onclick": () => move(feet)}, label))),
	);
}
export const turnFree = {
	title: () => useMark("other"),
	draw: session => drawWays(session, "other"),
};

/** What the DM asks for in a fight: saving throws, and armor class where the top of the sheet has no room for it. */
const drawSaves = session => h("div", {"class": "saves", "role": "group", "ariaLabel": "Saving throws", "data-tour": "saves"},
	h("div", {class: "save is-ac"}, h("span", {}, "AC"), h("button", {type: "button", class: "roll-button", title: "Where it comes from", onclick: () => showNumber(session, "Armor class", it => it.ac, {isPlain: true, key: "ac"})}, session.sheet.ac.value)),
	ABILITIES.map(([id, name]) => colored(h("div", {class: `save ${session.sheet.saves[id].isProficient ? "is-proficient" : ""}`, title: `${name} saving throw`}, h("span", {}, id.toUpperCase()), checkButton(session, `${name} save`, it => it.saves[id].total, {key: `save.${id}`})), "ability", name)),
);

/** Everything can be used again. */
function goOn (session) {
	let over = [];
	session.change(it => { over = nextRound(it, session.sheet); });
	session.offerUndo([`Round ${session.character.state.combat.round}: everything is ready again.`, over.length && `${over.join(", ")} ended.`].filter(Boolean).join(" "));
}

/** Show another part of the turn, from its start: what was scrolled away stays that way. */
function openPart (session, id) {
	session.look(view => { view.turn = id; });
	const [parts, card] = [document.querySelector(".round-parts"), [...document.querySelectorAll(".is-round .column > .card")].find(it => it.checkVisibility())];
	const hidden = card ? card.getBoundingClientRect().top - parts.getBoundingClientRect().bottom : 0;
	if (hidden < 0) scrollBy(0, hidden - 10);
}

const PARTS = [...Object.entries(TURN).map(([id, label]) => [id, label.replace(" action", "")]), ["other", "Free"], ["log", "Log"]];

/** The round, and going on to the next one. */
export const roundBar = {
	drawHead: session => {
		const combat = combatOf(session);
		return !combat ? [
			h("div", {class: "round-number"}, h("strong", {}, "Not in combat"), h("span", {class: "hint"}, "It also starts by itself with the first thing you do here")),
			h("div", {class: "buttons"},
				h("button", {"type": "button",
					"class": "button main",
					"data-tour": "start",
					"onclick": () => {
						const {value, plusDice, mode} = session.sheet.initiative;
						session.change(it => enterCombat(it, session.sheet));
						if (!session.isRollOff) rollCheck("Initiative", value, {session, plusDice, mode, onTotal: total => session.amend(it => { if (it.state.combat) it.state.combat.initiative = total; })});
					}}, glyph("dice-d20"), session.isRollOff ? "Start combat" : "Roll initiative"),
			),
			drawSaves(session),
		] : [
			h("div", {class: "round-number"}, h("span", {}, "Round"), h("strong", {}, combat.round), combat.initiative !== null && h("span", {class: "hint"}, `Initiative ${combat.initiative}`)),
			drawMovement(session),
			h("div", {class: "buttons"},
				iconButton("back", "Back to the round before", () => session.change(it => setRound(it, combat.round - 1)), {"disabled": combat.round === 1, "data-key": "round/back"}),
				h("button", {"type": "button", "class": "button main", "data-key": "round/next", "data-tour": "next", "onclick": () => goOn(session)}, "Next round", icon("open")),
				h("button", {"type": "button",
					"class": "button",
					"data-key": "round/reset",
					"onclick": () => {
						session.change(endCombat);
						session.offerUndo("The combat is over.");
					}}, "End combat"),
			),
			drawSaves(session),
		];
	},
	/** On a phone, one part of the turn is shown at a time. This stays in sight, with the way to the next round. */
	draw: session => h("div", {"class": "round-parts", "data-tour": "turn"},
		PARTS.map(([id, label]) => colored(h("button", {"type": "button", "class": combatOf(session)?.spent[id] ? "is-spent" : "", "ariaPressed": `${(session.character.view.turn ?? "action") === id}`, "data-key": `part/${id}`, "onclick": () => openPart(session, id)}, symbol("use", id) ?? glyph("list"), h("span", {}, label)), "use", id)),
		!!combatOf(session) && h("button", {"type": "button", "class": "round-next", "title": "Next round", "data-key": "round/next-part", "data-tour": "next", "onclick": () => goOn(session)}, glyph("forward-step"), h("span", {}, "Next")),
	),
};

/* ----- The log ----- */

const describeResult = ({hit, damage, type}) => [hit !== undefined && `${hit} to hit`, damage !== undefined && (type ? `${damage} ${type}` : `${damage} rolled`)].filter(Boolean).join(", ");
function drawEntry (session, it) {
	const result = describeResult(it);
	return h("li", {class: it.unit ? "" : "is-event"},
		it.unit ? useMark(it.unit === "own" ? "passive" : it.unit, {isShort: true}) : h("span", {class: "use-mark is-short"}, glyph("circle-small")),
		h("span", {class: "log-text"}, it.unit ? h("strong", {}, toPlain(it.name)) : it.name, it.note && h("small", {}, it.note), result && h("small", {class: "log-result"}, result)),
		iconButton("close", "Take it out of the log", () => session.change(character => removeEntry(character, it.id))),
	);
}

export const turnLog = {
	title: "What happened",
	draw: session => {
		const combat = combatOf(session);
		if (!combat) return h("p", {class: "hint"}, "What you do in combat shows up here, round by round.");
		const rounds = [...new Set([combat.round, ...combat.log.map(it => it.round).reverse()])].sort((a, b) => b - a);
		return [
			h("input", {"type": "text",
				"placeholder": "Note something down",
				"ariaLabel": "Note something down",
				"data-key": "log/own",
				"onkeydown": evt => {
					const name = evt.target.value.trim();
					if (evt.key !== "Enter" || !name) return;
					evt.target.value = "";
					use(session, {unit: null, name});
				}}),
			h("div", {"class": "log", "data-scroll": "log"}, rounds.map(round => {
				const list = combat.log.filter(it => it.round === round);
				return h("section", {}, h("h3", {}, `Round ${round}`), list.length ? h("ol", {}, list.map(it => drawEntry(session, it))) : h("p", {class: "hint"}, "Nothing yet."));
			})),
		];
	},
};
