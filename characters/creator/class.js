import {MAX_LEVEL, canBecome, changeClass, describeLevelsUpTo, rolledLevels, setClassLevel} from "../model/levels.js";
import {averageOf} from "../model/rules.js";
import {foldable, segments} from "../view.js";
import {h, icon, iconButton, toast} from "../../tools/shared/dom.js";
import {drawChoice} from "./choice.js";
import {drawPicker} from "./entity.js";
import {rollDice} from "../model/dice.js";
import {toText} from "../texts.js";
import {classesOf, refOf} from "../model/character.js";

/** The class step: the classes with their levels, hit points, and level by level what there is to choose and what the character gets. */

const isOfClass = (cls, id) => id === cls.id || !!id?.startsWith(`${cls.id}/`);

/** The classes that an Aspiration levels up to, as `first` for the list of classes. */
export function firstClasses ({sheet: {aspiration}}) {
	if (!aspiration?.levelsUpTo?.length) return null;
	return {is: it => canBecome(aspiration, refOf(it)), text: describeLevelsUpTo(aspiration), all: "Show all classes"};
}

export function drawClass (session) {
	const {character, sheet, ui} = session;
	const all = classesOf(character);
	const at = Math.min(ui.classAt ?? 0, all.length - 1);
	const {ref, level} = all[at];
	const open = i => { ui.classAt = i; session.show(); };
	const nameOf = it => it ? session.books.get("class", it)?.name ?? it.split("|")[0] : "New class";
	const add = () => {
		if (character.levels.length >= MAX_LEVEL) return toast(`Level ${MAX_LEVEL} is the highest.`);
		ui.classAt = all.length;
		session.change(it => { it.levels.push({class: null}); });
	};
	return [
		!!all[0].ref && h("div", {class: "class-tabs"},
			all.map((it, i) => h("button", {"type": "button", "class": "chip", "ariaPressed": `${i === at}`, "data-key": `class/${i}`, "onclick": () => open(i)}, nameOf(it.ref), h("b", {}, it.level))),
			all.every(it => it.ref) && h("button", {"type": "button", "class": "text-button", "data-key": "class/add", "onclick": add}, icon("add"), "Another class"),
			all.length > 1 && h("span", {class: "hint"}, `Level ${character.levels.length} in total`),
		),
		sheet.warnings.filter(it => it.step === "class").map(it => h("p", {class: "warning"}, it.text)),
		drawPicker(session, {
			kind: "class",
			current: ref,
			first: at === 0 ? firstClasses(session) : null,
			isOption: it => !all.some((other, i) => i !== at && other.ref === `${it.name}|${it.source}`),
			pick: to => session.change(it => changeClass(it, ref, to)),
			intro: () => drawLevelStepper(session, {ref, level, isOnly: all.length === 1}),
			draw: () => {
				const cls = sheet.classes.find(it => it.ref === ref);
				return cls && [drawHitPoints(session, ref), drawLevels(session, cls)];
			},
			empty: "There are no classes in the books.",
		}),
	];
}

function drawLevelStepper (session, {ref, level, isOnly}) {
	const highest = MAX_LEVEL - session.character.levels.length + level;
	const set = to => session.change(it => setClassLevel(it, ref, to));
	return h("div", {class: "level-stepper"},
		h("span", {}, "Level"),
		iconButton("less", "One level less", () => set(level - 1), {"disabled": level <= 1, "data-key": "level/less"}),
		h("select", {"ariaLabel": "Level", "data-key": "level", "onchange": evt => set(Number(evt.target.value))}, Array.from({length: highest}, (_, i) => h("option", {value: i + 1, selected: i + 1 === level}, i + 1))),
		iconButton("add", "One level more", () => set(level + 1), {"disabled": level >= highest, "data-key": "level/more"}),
		!isOnly && h("button", {type: "button", class: "text-button", onclick: () => { session.ui.classAt = 0; set(0); }}, "Remove this class"),
	);
}

/* ----- Hit points ----- */

const HIT_POINTS = [["average", "Average"], ["rolled", "Rolled"]];

/** The average of the hit die, or what was rolled at each level. The first level always gives the most. */
function drawHitPoints (session, ref) {
	const {character, books, ui} = session;
	const rows = rolledLevels(character).filter(it => it.row.class === ref);
	if (!rows.length) return null;
	const faces = books.get("class", ref).hd.faces;
	const key = `hp/${ref}`;
	const isRolled = rows.some(({row}) => row.hp != null) || ui[key] === "rolled";
	const setHow = how => {
		ui[key] = how;
		if (how === "average") session.change(({levels}) => { for (const {index} of rows) delete levels[index].hp; });
		else session.show();
	};
	const open = rows.filter(({row}) => row.hp == null);
	return h("section", {class: "choice"},
		h("header", {}, h("h2", {}, "Hit points"), h("span", {class: "progress"}, isRolled ? `One d${faces} for each level after the first` : `${averageOf(faces)} for each level after the first`)),
		segments(HIT_POINTS, isRolled ? "rolled" : "average", setHow, {key}),
		isRolled && [
			h("div", {class: "hp-rolls"}, rows.map(({row, index}) => hitPointInput(session, {row, index, faces}))),
			!!open.length && h("button", {"type": "button", "class": "button", "data-key": `${key}/roll`, "onclick": () => session.change(({levels}) => { for (const {index} of open) levels[index].hp = rollDice(`1d${faces}`).total; })}, open.length === rows.length ? "Roll them all" : "Roll the others"),
		],
	);
}

/** What was rolled at a level. Empty, the average counts. */
export function hitPointInput (session, {row, index, faces}) {
	const input = h("input", {
		"type": "text",
		"inputMode": "numeric",
		"placeholder": `${averageOf(faces)}`,
		"value": row.hp ?? "",
		"data-key": `hp/${index}`,
		"onchange": () => {
			const value = Number(input.value);
			session.change(({levels}) => {
				if (input.value.trim() && value >= 1 && value <= faces) levels[index].hp = Math.floor(value);
				else delete levels[index].hp;
			});
		},
	});
	return h("label", {class: "hp-roll"}, h("span", {}, `Level ${index + 1}`), input);
}

/* ----- Level by level ----- */

function drawLevels (session, cls) {
	const {choices, features} = session.sheet;
	const asked = choices.filter(it => it.step === "class" && isOfClass(cls, it.id));
	const given = features.filter(it => it.kind === "class" && isOfClass(cls, it.classId));
	return h("div", {class: "class-levels"}, Array.from({length: cls.level}, (_, i) => i + 1).map(level => {
		const [toChoose, gets] = [asked.filter(it => it.at === level), given.filter(it => (it.level ?? 1) === level)];
		if (!toChoose.length && !gets.length) return null;
		const left = toChoose.filter(it => it.missing).length;
		return h("section", {class: "class-level"},
			h("header", {}, h("h2", {}, `Level ${level}`), !!left && h("span", {class: "step-left"}, `${left} left`)),
			toChoose.map(it => drawChoice(it, session)),
			!!gets.length && h("div", {class: "about"}, gets.map(it => drawFeature(session, it, cls.level === 1))),
		);
	}));
}

/** The name of a feature, which unfolds its text. It stays unfolded while the page is drawn again. */
export function drawFeature ({ui}, feature, isOpenAtFirst) {
	const open = ui.unfolded ??= new Map();
	return foldable(feature.name, {draw: () => toText(feature.entries), isOpen: open.get(feature.id) ?? isOpenAtFirst, onToggle: isOpen => { open.set(feature.id, isOpen); }});
}
