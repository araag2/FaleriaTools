import {goBack, showDetails} from "../details.js";
import {glyph, signed} from "../view.js";
import {h, toast} from "../../tools/shared/dom.js";
import {rollInitiative, setInitiative, startCombat} from "../model/encounter/turns.js";
import {drawToken} from "../creature.js";

/** Who goes first: monsters are rolled already, and the DM types what the players say. */

const readNumber = txt => /^\s*[+\-−]?\d{1,3}\s*$/.test(txt) ? Number(txt.replace("−", "-")) : null;

export function showInitiative (session) {
	const {encounter, table} = session;
	const heroes = table.fighters.filter(it => it.hero);
	const others = table.fighters.filter(it => !it.hero);
	/** What everyone has: {id: number} */
	const numbers = Object.fromEntries(table.fighters.map(it => [it.id, it.initiative]));
	const settings = {...encounter.settings};
	const roll = (all, isAgain) => Object.assign(numbers, rollInitiative({settings}, {fighters: all}, {isAgain}));
	roll(others, false);

	const list = h("div", {class: "initiative"});
	const start = () => {
		goBack();
		Object.assign(session.ui, {isOpen: false, roll: null});
		session.change(it => {
			it.settings = settings;
			setInitiative(it, session.table, numbers);
		});
		let news;
		session.amend(it => { news = startCombat(it, session.table); });
		if (news.length) toast(news.join(" "));
	};
	/** Enter goes on to the next one, and starts at the end. */
	const goOn = evt => {
		if (evt.key !== "Enter") return;
		evt.preventDefault();
		const all = [...list.querySelectorAll("input[type=text]")];
		const next = all.slice(all.indexOf(evt.target) + 1).find(it => !it.value.trim());
		if (next) next.focus();
		else start();
	};
	const drawLine = (all, {again}) => {
		const [it] = all;
		const input = h("input", {type: "text", inputMode: "numeric", value: `${numbers[it.id] ?? ""}`, placeholder: "–", ariaLabel: `Initiative of ${it.base}`, onkeydown: goOn, oninput: () => { for (const {id} of all) numbers[id] = readNumber(input.value); }});
		return h("label", {class: "initiative-line"},
			drawToken(it, glyph("user")),
			h("span", {class: "line-name"}, all.length > 1 ? `${it.base} × ${all.length}` : it.name, !!it.hero && it.left < it.hp && h("small", {title: "Hit points from the last fight"}, `${it.left} / ${it.hp}`)),
			h("span", {class: "hint"}, signed(it.roll.bonus)),
			input,
			h("button", {type: "button", class: "icon-button", title: `Roll for ${it.base}`, ariaLabel: `Roll for ${it.base}`, onclick: evt => { evt.preventDefault(); again(); input.value = numbers[it.id]; }}, glyph("dice-d20")),
		);
	};
	/** Also for a player who doesn't want to. */
	const rollOne = all => () => roll(all.map(it => ({...it, hero: null})), true);
	const draw = () => {
		const groups = new Map();
		for (const it of others) {
			const key = settings.isRolledAlone ? it.id : `${it.side}/${it.base}/${numbers[it.id]}`;
			groups.set(key, [...groups.get(key) ?? [], it]);
		}
		list.replaceChildren(...[
			heroes.length && h("section", {}, h("h3", {}, "Players"), heroes.map(it => drawLine([it], {again: rollOne([it])}))),
			others.length && h("section", {}, h("h3", {}, "Monsters"), [...groups.values()].map(all => drawLine(all, {again: rollOne(all)}))),
		].filter(Boolean));
	};
	draw();
	showDetails({
		title: "Roll initiative",
		subtitle: heroes.length ? "Type what the players rolled. Whoever has no number goes last." : "",
		content: [
			list,
			others.length > 1 && h("label", {class: "check"}, h("input", {type: "checkbox",
				checked: !!settings.isRolledAlone,
				onchange: evt => {
					settings.isRolledAlone = evt.target.checked;
					roll(others, true);
					draw();
				}}), "Each monster rolls its own"),
			h("button", {type: "button", class: "button main start-button", onclick: start}, "Start"),
		],
	});
	list.querySelector("input")?.focus();
}
