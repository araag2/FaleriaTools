import {h, iconButton} from "../../tools/shared/dom.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {ABILITIES, ABILITY_NAMES, POINTS, STANDARD_ARRAY, isBonusPossible, modifier, pointsSpent, requirementsOf} from "../model/rules.js";
import {signed} from "../view.js";

/** The stats: point buy or the standard array, and the bonus of +2 and +1, or three times +1. */

const METHODS = [["points", "Point buy"], ["array", "Standard array"], ["free", "Own scores"]];
const LIMITS = {points: [8, 15], free: [1, 20]};

export function drawStats (session) {
	const {character, sheet} = session;
	const {method, base, bonus} = character.stats;
	const change = fn => session.change(({stats}) => fn(stats));

	const setMethod = to => change(stats => {
		if (to === stats.method) return;
		// The array goes to the stats in the order of what they were, so that switching keeps the idea
		if (to === "array") {
			const order = ABILITIES.map(([id]) => id).sort((a, b) => stats.base[b] - stats.base[a]);
			order.forEach((id, i) => { stats.base[id] = STANDARD_ARRAY[i]; });
		}
		if (to === "points" && pointsSpent(stats.base) === null) for (const [id] of ABILITIES) stats.base[id] = 8;
		stats.method = to;
	});
	const swap = (id, value) => change(stats => {
		const other = ABILITIES.map(([it]) => it).find(it => stats.base[it] === value);
		if (other) stats.base[other] = stats.base[id];
		stats.base[id] = value;
	});

	const spent = pointsSpent(base);
	const left = POINTS - spent;
	const canRaise = id => {
		if (base[id] >= LIMITS[method][1]) return false;
		return method !== "points" || pointsSpent({...base, [id]: base[id] + 1}) <= POINTS;
	};
	const others = sheet.statBonuses;
	const isPossible = to => isBonusPossible(to, others);
	/** A mortal type can allow something else, such as +3 to one score. That takes the place of the usual bonus. */
	const isInstead = (id, value) => value > 2 && others.some(it => it[id] === value);
	const setBonus = (id, value) => change(stats => {
		if (stats.bonus[id] === value) delete stats.bonus[id];
		else if (isInstead(id, value)) stats.bonus = {...others.find(it => it[id] === value)};
		else {
			for (const [other, given] of Object.entries(stats.bonus)) if (isInstead(other, given)) delete stats.bonus[other];
			stats.bonus[id] = value;
		}
	});
	const canGive = (id, value) => isInstead(id, value) || isPossible(Object.fromEntries(Object.entries({...bonus, [id]: value}).filter(([other, given]) => !isInstead(other, given))));
	const valuesFor = id => [1, 2, ...others.map(it => it[id]).filter(it => it > 2)];

	const main = new Set(sheet.classes[0] ? requirementsOf(sheet.classes[0].ent).flat().map(([id]) => id) : []);
	const card = ([id, name]) => {
		const {score, mod} = sheet.abilities[id];
		const step = (sign, label, by, isOff) => iconButton(sign, `${label} ${name}`, () => change(stats => { stats.base[id] += by; }), {"disabled": isOff, "data-key": `${id}/${by}`});
		const select = method === "array" && h("select", {ariaLabel: `${name} before the bonus`, onchange: evt => swap(id, Number(evt.target.value))}, STANDARD_ARRAY.map(it => h("option", {value: it, selected: it === base[id]}, it)));
		return h("div", {class: "stat"},
			colored(h("div", {class: "stat-name"}, symbol("ability", name), h("strong", {}, name)), "ability", name),
			main.has(id) && h("span", {class: "stat-note", title: `A main ability of the ${sheet.classes[0].ent.name}`}, "Main"),
			h("div", {class: "stat-total"}, h("b", {}, signed(mod)), h("span", {}, score)),
			h("div", {class: "stat-base"}, select || [step("less", "Lower", -1, base[id] <= LIMITS[method][0]), h("span", {}, base[id]), step("add", "Raise", 1, !canRaise(id))]),
			h("div", {class: "stat-bonus", role: "group", ariaLabel: `Bonus to ${name}`}, valuesFor(id).map(value => {
				const isOn = bonus[id] === value;
				return h("button", {"type": "button", "ariaPressed": `${isOn}`, "disabled": !isOn && !canGive(id, value), "data-key": `${id}/bonus/${value}`, "onclick": () => setBonus(id, value)}, `+${value}`);
			})),
		);
	};

	const given = Object.entries(bonus).filter(([, value]) => value).map(([id, value]) => `+${value} ${ABILITY_NAMES[id]}`);
	const isBonusOpen = sheet.warnings.some(it => it.step === "stats" && /bonus/.test(it.text));
	const problems = sheet.warnings.filter(it => it.step === "stats" && !it.isOpen);
	return [
		h("div", {class: "stats-bar"},
			h("div", {class: "segments", role: "tablist"}, METHODS.map(([to, label]) => h("button", {type: "button", role: "tab", ariaSelected: `${to === method}`, onclick: () => setMethod(to)}, label))),
			method === "points" && h("div", {class: `points ${left ? "is-open" : ""}`}, h("b", {}, spent === null ? "?" : left), " of 27 points left"),
		),
		h("div", {class: "stats"}, ABILITIES.map(card)),
		h("p", {class: isBonusOpen ? "bonus-line is-open" : "bonus-line"}, h("strong", {}, "Your bonus: "), given.length ? given.join(", ") : "", isBonusOpen && `${given.length ? ". " : ""}Give +2 to one and +1 to another, or +1 to three.`),
		others.map(it => h("p", {class: "hint"}, `As ${sheet.race.name}, you can also give ${Object.entries(it).map(([id, value]) => `+${value} to ${ABILITY_NAMES[id]}`).join(" and ")} instead.`)),
		problems.map(it => h("p", {class: "warning"}, it.text)),
		method === "points" && h("p", {class: "hint"}, `A score costs more as it gets higher: 14 costs 7 points and 15 costs 9. The number on top is the modifier (${signed(modifier(8))} at 8, ${signed(modifier(15))} at 15).`),
	];
}
