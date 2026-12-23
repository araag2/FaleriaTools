import {BUFFS} from "../model/buffs.js";
import {endConcentration} from "../model/lasting.js";
import {TURN, dash, endCombat, movementOf, removeEntry, riddenBy, setMoved, setRound, setSpent, setWayToMove, speedsNow, wayToMove} from "../model/round.js";
import {attack, drawBar, use} from "./use.js";
import {canUse, changeItem, enterCombat, heal, leaveForm, leftOf, nextRound, removeItem, startBuff, toggleCondition} from "../model/play.js";
import {POINTS_ID, costOf} from "../model/spellcasting.js";
import {sentence, spellLevelName} from "../model/rules.js";
import {attacksFor, chargedItems, describeAttack, extraBonusActions, showAttack, spellsFor, standardActions} from "./actions.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {drawIcon, showItem} from "./items.js";
import {glyph, signed} from "../view.js";
import {h, icon, iconButton, menuButton, toast} from "../../tools/shared/dom.js";
import {rollAmount, rollCheck} from "../rolls.js";
import {schoolOf, shortSpell, toPlain, toText} from "../texts.js";
import {showDetails, showEntry} from "../details.js";
import {spellMarks, useMark} from "../marks.js";
import {mountsOf, rideOn, summonActs} from "./summons.js";
import {castButton, diceOf} from "./spells.js";
import {drawDice, featuresFor, startFeature, usingNotes} from "./features.js";
import {typeOf} from "../model/equipment.js";
import {describeUses} from "./uses.js";

/** The Round tab: what the character can do this turn, what is used up, and what happened in each round. */

/* ----- What can be done ----- */

/**
 * One way to use an action and the like. `sign` is an icon, `marks` and `note` are below the name, `open` shows the details,
 * and `button` does it: a [label, function], or an element. Without a function, it can't be done now.
 */
function drawWay ({sign = null, name, marks = null, note = "", open, more = null, button}) {
	const [label, onclick] = Array.isArray(button) ? button : [];
	return h("div", {class: "way"},
		h("button", {type: "button", class: "way-main", title: "Read about it", onclick: open}, sign, h("span", {class: "line-name"}, name, h("small", {class: "use-marks"}, marks, note))),
		more,
		label ? h("button", {"type": "button", "class": "way-use", "disabled": !onclick, "data-key": `way/${name}/${label}`, onclick}, label) : button,
	);
}

/** Several notes in a row, which can be elements. */
const joined = (...notes) => h("span", {}, notes.filter(Boolean).flatMap((it, i) => i ? [" · ", it] : [it]));
const drawHit = ({value, plusDice, mode}) => h("span", {}, h("b", {}, signed(value), plusDice), " to hit", mode && ` with ${mode.toLowerCase()}`);
const drawDamage = (dice, type) => colored(h("b", {class: "damage"}, dice, symbol("damage", type)), "damage", type);

const attackWays = (session, unit) => (unit === "reaction" ? session.sheet.attacks.filter(it => it.kind === "melee" && it.unit === "action") : attacksFor(session, unit))
	.map(it => ({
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
	if (dice && !session.character.view.isRollOff) rollAmount(session, item.name, dice, {actions: isHealing ? [["Heal yourself", total => session.change(it => heal(it, session.sheet, total))]] : []});
}
const itemWays = session => [
	...session.sheet.items.filter(it => ["P", "SC"].includes(typeOf(it))).map(item => ({item, note: item.count > 1 ? `${item.count} left` : "The last one", label: "Use", fn: () => useUp(session, item)})),
	...chargedItems(session).map(({item, uses}) => {
		const left = uses.max - (session.character.state.uses[item.id] ?? 0);
		return {item, note: `${left} of ${uses.max} charges`, label: "Use", fn: left > 0 ? () => use(session, {unit: "action", name: item.name}, it => { it.state.uses[item.id] = (it.state.uses[item.id] ?? 0) + 1; }) : null};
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
const standardWays = (session, unit, all = standardActions(session, unit)) => all.filter(it => isShown(session, it)).map(ent => {
	const [sign, note] = SHORT_TEXTS[ent.name] ?? ["circle-small", ""];
	return {sign: drawSign(sign), name: ent.name, note, open: () => showEntry("action", ent), button: ["Use", () => use(session, {unit, name: ent.name}, EFFECTS[ent.name])]};
});
const SHORT_TEXTS = {
	"Dash": ["person-running", "Move as far again"],
	"Disengage": ["person-walking", "No opportunity attacks against you"],
	"Dodge": ["shield-halved", "Attacks against you have disadvantage"],
	"Escape a Grapple": ["link-slash", "Athletics or Acrobatics"],
	"Grapple": ["hand-back-fist", "Athletics against theirs"],
	"Help": ["hand-holding", "Give an ally advantage"],
	"Hide": ["hood-cloak", "Stealth"],
	"Ready": ["hourglass-half", "Act later, as a reaction"],
	"Search": ["magnifying-glass", "Perception or Investigation"],
	"Shove": ["hand", "Knock prone or push 5 ft."],
	"Stabilize a Creature": ["staff-snake", "Medicine, DC 10"],
	"Use an Object": ["flask", "A second one this turn"],
	"Two-Weapon Fighting": ["swords", "After an attack with a light weapon in each hand"],
};

const FREE = [["Handle an object", "hand", "Draw a weapon, open a door: one each turn"], ["Drop something", "arrow-down", "What you hold"], ["Say something", "comment", "A few words"]];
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
		...FREE.map(([name, sign, note]) => ({sign: drawSign(sign), name, note, button: ["Do it", () => use(session, {unit: "other", name})]})),
	].filter(Boolean);
};

const summonWays = session => summonActs(session).map(({creature, part, open, fn}) => ({
	sign: colored(h("span", {class: "item-icon"}, symbol("creature", creature.type ?? "") ?? glyph("sparkles")), "creature", creature.type),
	name: part.name,
	note: joined(creature.name, part.hit != null && drawHit({value: part.hit, plusDice: ""}), part.damage?.map(it => it.type ? drawDamage(it.dice, it.type) : it.dice)),
	open,
	button: ["Use", () => fn(session)],
}));

/** Everything that can be done with one part of the turn: [title, ways] */
function groupsFor (session, unit) {
	if (unit === "other") return [["Summoned creatures", summonWays(session)], ["Features", featuresFor(session, unit).map(it => featureWay(session, it))], ["Everyone can", freeWays(session)]];
	const spells = spellsFor(session, unit);
	const levels = [...new Set(spells.map(it => it.spell.level))].sort((a, b) => a - b);
	const {slots, points} = session.sheet.spellcasting;
	const slotsOf = level => {
		if (points && level) return ` · ${costOf(level).cost} of ${leftOf(session.character, session.sheet, POINTS_ID)} points`;
		return level && slots[level - 1] ? ` · ${slots[level - 1] - (session.character.state.slots[level] ?? 0)} of ${slots[level - 1]} slots` : "";
	};
	return [
		[unit === "reaction" ? "Opportunity attack" : "Attacks", attackWays(session, unit)],
		["Features", featuresFor(session, unit).map(it => featureWay(session, it))],
		...levels.map(level => [level ? `${spellLevelName(level)} spells${slotsOf(level)}` : "Cantrips", spells.filter(it => it.spell.level === level).map(it => spellWay(session, it))]),
		["Items", unit === "action" ? itemWays(session) : []],
		...(unit === "bonus" ? extraBonusActions(session).map(([{name}, all]) => [name, standardWays(session, unit, all)]) : []),
		["Everyone can", unit === "reaction" ? [{sign: drawSign("hourglass-half"), name: "Readied action", note: "What you held back with Ready", button: ["Use", () => use(session, {unit, name: "Readied action"})]}] : standardWays(session, unit)],
	];
}

/* ----- The cards ----- */

const combatOf = session => session.character.state.combat;
const begin = (session, initiative = null) => session.change(it => enterCombat(it, session.sheet, initiative));

/** The part of the turn, as a large button: tap it when it is used in another way, or to get it back. */
function drawToken (session, unit) {
	const isSpent = !!combatOf(session)?.spent[unit];
	return colored(h("button", {
		"type": "button",
		"class": "token",
		"ariaPressed": `${isSpent}`,
		"title": isSpent ? "Give it back" : "Mark it as used",
		"data-key": `token/${unit}`,
		"onclick": () => session.change(it => { if (!it.state.combat) enterCombat(it, session.sheet); setSpent(it, unit, !isSpent); }),
	}, symbol("use", unit), h("strong", {}, TURN[unit]), h("span", {}, isSpent ? "Used" : "Ready")), "use", unit);
}

const drawWays = (session, unit) => h("div", {"class": "ways", "data-scroll": `ways/${unit}`}, groupsFor(session, unit).filter(([, ways]) => ways.length).map(([title, ways]) => h("section", {}, h("h3", {}, title), ways.map(drawWay))));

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
	const move = feet => session.change(it => { if (!it.state.combat) enterCombat(it, sheet); setMoved(it, sheet, moved + feet); });
	return h("div", {class: "movement"},
		h("div", {class: "movement-head"}, wayMenu(session), h("span", {}, h("b", {}, `${max - moved}`), ` of ${max} ft. left`)),
		drawBar(max ? (max - moved) / max : 0),
		h("div", {class: "buttons"}, [[-5, "Back 5"], [5, "Move 5"], [10, "10"], [max - moved, "All"]].map(([feet, label]) => h("button", {"type": "button", "class": "button", "disabled": feet < 0 ? !moved : !(max - moved), "data-key": `move/${label}`, "onclick": () => move(feet)}, label))),
	);
}
export const turnFree = {
	title: () => useMark("other"),
	draw: session => drawWays(session, "other"),
};

const PARTS = [...Object.entries(TURN).map(([id, label]) => [id, label.replace(" action", "")]), ["other", "Free"], ["log", "Log"]];

/** The round, and going on to the next one. */
export const roundBar = {
	drawHead: session => {
		const combat = combatOf(session);
		const next = () => {
			let over = [];
			session.change(it => { over = nextRound(it, session.sheet); });
			toast([`Round ${session.character.state.combat.round}: everything is ready again.`, over.length && `${over.join(", ")} ended.`].filter(Boolean).join(" "), ["Undo", () => session.undo()]);
		};
		return !combat ? [
			h("div", {class: "round-number"}, h("strong", {}, "Not in combat"), h("span", {class: "hint"}, "It also starts by itself with the first thing you do here")),
			h("div", {class: "buttons"},
				h("button", {type: "button",
					class: "button main",
					onclick: () => {
						const {initiative} = session.sheet;
						if (session.character.view.isRollOff) begin(session);
						else {
							begin(session);
							rollCheck("Initiative", initiative.value, {session, plusDice: initiative.plusDice, mode: initiative.mode, onTotal: total => session.amend(it => { if (it.state.combat) it.state.combat.initiative = total; })});
						}
					}}, glyph("dice-d20"), session.character.view.isRollOff ? "Start combat" : "Roll initiative"),
			),
		] : [
			h("div", {class: "round-number"}, h("span", {}, "Round"), h("strong", {}, combat.round), combat.initiative !== null && h("span", {class: "hint"}, `Initiative ${combat.initiative}`)),
			drawMovement(session),
			h("div", {class: "buttons"},
				iconButton("back", "Back to the round before", () => session.change(it => setRound(it, combat.round - 1)), {"disabled": combat.round === 1, "data-key": "round/back"}),
				h("button", {"type": "button", "class": "button main", "data-key": "round/next", "onclick": next}, "Next round", icon("open")),
				h("button", {"type": "button",
					"class": "button",
					"data-key": "round/reset",
					"onclick": () => {
						session.change(endCombat);
						toast("The combat is over.", ["Undo", () => session.undo()]);
					}}, icon("undo"), h("span", {}, "Reset")),
			),
		];
	},
	/** On a phone, one part of the turn is shown at a time. */
	draw: session => h("div", {class: "round-parts"}, PARTS.map(([id, label]) => colored(h("button", {"type": "button", "class": combatOf(session)?.spent[id] ? "is-spent" : "", "ariaPressed": `${(session.character.view.turn ?? "action") === id}`, "data-key": `part/${id}`, "onclick": () => session.look(view => { view.turn = id; })}, symbol("use", id) ?? glyph("list"), h("span", {}, label)), "use", id))),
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
