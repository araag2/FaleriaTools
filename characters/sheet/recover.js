import {POINT_COSTS} from "../model/rules.js";
import {POINTS_ID} from "../model/spellcasting.js";
import {drawStepper} from "./uses.js";
import {goBack, showDetails} from "../details.js";
import {h, toast} from "../../tools/shared/dom.js";
import {leftOf, pointsFromSlot, recoverSlot, slotFromPoints, spend, spentSlots} from "../model/play.js";
import {describeCost, use, useFeature} from "./use.js";
import {spellLevelName} from "../texts.js";

/** Getting spell slots back with a feature, and turning points into slots and slots into points. */

const HIGHEST = 5;

/** Arcane Recovery and the like: slots whose levels together are at most `levels`, or one slot of up to that level. Someone who casts with points gets what those slots would cost. */
export function showRecovery (session, feature) {
	const {levels, isOne} = feature.recovers;
	const {points, highest} = session.sheet.spellcasting;
	const picked = new Map();
	const all = points
		? Array.from({length: Math.min(HIGHEST, highest, levels)}, (_, i) => ({level: i + 1, spent: Infinity}))
		: spentSlots(session.character, Math.min(HIGHEST, levels));
	const sum = () => [...picked].reduce((total, [level, count]) => total + (isOne ? count * levels : level * count), 0);
	const el = h("div", {class: "recover"});
	const draw = () => {
		const left = levels - sum();
		const row = ({level, spent}) => {
			const count = picked.get(level) ?? 0;
			const set = to => () => { picked.set(level, to); draw(); };
			return h("div", {class: "line"},
				h("span", {class: "line-name"}, spellLevelName(level), h("small", {}, points ? `${POINT_COSTS[level]} points each` : `${spent} spent`)),
				drawStepper({value: count, key: `recover/${level}`, less: count ? set(count - 1) : null, more: count < spent && (isOne ? levels : level) <= left ? set(count + 1) : null}),
			);
		};
		el.replaceChildren(
			h("p", {class: "hint"}, isOne ? `One slot of up to level ${levels}.` : `Slots of up to ${levels} level${levels === 1 ? "" : "s"} together, none higher than 5. ${left} left.`),
			...all.map(row),
			...all.length ? [] : [h("p", {}, "No slots are spent.")],
			h("button", {"type": "button",
				"class": "button main",
				"disabled": !sum(),
				"data-key": "recover/ok",
				"onclick": () => {
					goBack();
					useFeature(session, feature, it => {
						for (const [level, count] of picked) for (let i = 0; i < count; i++) if (points) spend(it, session.sheet, POINTS_ID, -POINT_COSTS[level]); else recoverSlot(it, level);
					});
					toast(`${feature.name}: ${points ? "your points are" : "the slots are"} back.`, ["Undo", () => session.undo()]);
				}}, "Get them back"),
		);
	};
	draw();
	showDetails({title: feature.name, content: el});
}

/** Font of Magic, for a sorcerer who casts with slots: each step takes a bonus action. */
export function showConversion (session, feature) {
	const convert = (note, fn) => use(session, {unit: feature.activation, name: feature.name, note}, fn);
	showDetails({
		title: feature.name,
		draw: () => {
			const {character, sheet} = session;
			const {slots} = sheet.spellcasting;
			const left = leftOf(character, sheet, feature.id);
			const max = sheet.resources.find(it => it.id === feature.id)?.max ?? 0;
			const row = (level, note, label, onclick) => h("div", {class: "line"},
				h("span", {class: "line-name"}, spellLevelName(level), h("small", {}, note)),
				h("button", {"type": "button", "class": "button", "disabled": !onclick, "data-key": `convert/${level}/${label}`, onclick}, label),
			);
			const spent = spentSlots(character, HIGHEST);
			return [
				h("p", {}, h("b", {}, left), ` of ${max} sorcery points left`),
				h("div", {class: "part"},
					h("h3", {}, "Points into a slot"),
					spent.map(({level, cost}) => row(level, `${spentSlots(character).find(it => it.level === level).spent} spent`, `Get one for ${describeCost({name: "point", amount: cost})}`, cost <= left ? () => convert(`A slot of level ${level}`, it => slotFromPoints(it, session.sheet, feature.id, level)) : null)),
					!spent.length && h("p", {class: "hint"}, "No slots are spent."),
				),
				h("div", {class: "part"},
					h("h3", {}, "A slot into points"),
					slots.map((count, i) => ({level: i + 1, free: count - (character.state.slots[i + 1] ?? 0)})).map(({level, free}) => row(level, `${free} left`, `Turn one into ${describeCost({name: "point", amount: level})}`, free && left < max ? () => convert(`${level} points for a slot`, it => pointsFromSlot(it, session.sheet, feature.id, level)) : null)),
				),
			];
		},
	});
}
