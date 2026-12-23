import {MAX_LEVEL, changeClass, compareSheets, levelDown, levelUp, nextLevels} from "../model/levels.js";
import {describeRequirements, drawFeature, hitPointInput} from "./class.js";
import {h, icon, iconButton} from "../../tools/shared/dom.js";
import {averageOf} from "../model/rules.js";
import {drawChoice} from "./choice.js";
import {drawPicker} from "./entity.js";
import {ownItems} from "../model/equipment.js";
import {redraw, segments, signed} from "../view.js";
import {rollDice} from "../model/dice.js";
import {themeButton} from "../../tools/shared/theme.js";
import {toText, entriesOf} from "../texts.js";

/**
 * Leveling up: which class it goes to, then only what is new. `session.ui.levelUp` remembers the sheet from before, to compare with:
 *   {before, isNewClass, candidate, asked}, where `asked` are the ids of the choices that were shown, so that they stay once they are made
 */

export function showLevelUp (root, session, {go, id}) {
	const main = h("main", {class: "level-up-main"});
	const aside = h("aside", {class: "summary"});
	const bar = h("header", {class: "bar"},
		iconButton("back", "Character sheet", () => go(id)),
		h("span", {class: "bar-title"}, session.character.name || "Unnamed character"),
		themeButton(),
	);
	const draw = () => {
		const state = session.ui.levelUp ??= {before: session.sheet};
		const isTaken = session.sheet.level > state.before.level;
		const [content, numbers] = isTaken ? drawNews(session, state, {done: () => { session.ui.levelUp = null; go(id); }}) : [drawClasses(session, state), null];
		redraw(main, content);
		aside.hidden = !numbers;
		redraw(aside, numbers ?? []);
	};
	root.replaceChildren(h("div", {class: "level-up"}, bar, h("div", {class: "level-up-panes"}, main, aside)));
	draw();
	scrollTo(0, 0);
	return ({isTyping}) => { if (!isTyping) draw(); };
}

/* ----- Which class ----- */

function take (session, ref) {
	const {ui, sheet} = session;
	ui.levelUp = {before: sheet, isNewClass: !sheet.classes.some(it => it.ref === ref)};
	session.change(it => {
		if (!it.levels.length) ownItems(it, sheet); // who grows into a class keeps the equipment it has
		if (it.levels.at(-1)?.class === null) changeClass(it, null, ref); // a class that was never picked
		else levelUp(it, ref);
	});
	scrollTo(0, 0);
}

function drawClasses (session, state) {
	const {character, sheet, books} = session;
	const next = nextLevels(character);
	const level = sheet.level + 1;
	if (sheet.level >= MAX_LEVEL) return [h("h1", {}, `Level ${MAX_LEVEL}`), h("p", {class: "hint"}, "There are no levels above this one.")];
	const redrawAll = () => session.onChange({isTyping: false});
	if (!next.length || state.isNewClass) {
		return [
			h("h1", {}, next.length ? "Another class" : `Level ${level}: which class?`),
			!!next.length && h("button", {type: "button", class: "text-button go-back", onclick: () => { state.isNewClass = false; redrawAll(); }}, icon("back"), "Back to your classes"),
			drawPicker(session, {
				kind: "class",
				current: state.candidate ?? null,
				isOption: it => !next.some(({ref}) => ref === `${it.name}|${it.source}`),
				pick: ref => { state.candidate = ref; redrawAll(); },
				intro: ent => {
					const needs = next.length ? describeRequirements(ent) : "";
					return [
						h("button", {type: "button", class: "button main", onclick: () => take(session, state.candidate)}, `Take level 1 of ${ent.name}`),
						needs && h("p", {class: "hint"}, `To have it next to another class, a character needs ${needs}.`),
					];
				},
				draw: ent => h("div", {class: "about"}, namesAt(ent, 1), toText(entriesOf(ent))),
				empty: "There are no classes in the books.",
			}),
		];
	}
	const option = (title, text, onclick) => h("button", {type: "button", class: "big-option", onclick}, h("strong", {}, title), h("span", {}, text));
	return [
		h("h1", {}, `Level ${level}`),
		h("p", {class: "hint step-hint"}, "Which class does this level go to?"),
		h("div", {class: "big-options"},
			next.map(({ref, level: to}) => {
				const ent = books.get("class", ref);
				return ent && option(`${ent.name} ${to}`, namesAt(ent, to), () => take(session, ref));
			}),
			option("Another class", "Start with a second class, next to the one you have.", () => { state.isNewClass = true; redrawAll(); }),
		),
	];
}

/** "Extra Attack, Martial Archetype feature": what a level of a class brings. */
const namesAt = (ent, level) => [...new Set((ent.classFeatures[level - 1] ?? []).filter(it => !it.isClassFeatureVariant).map(it => it.name))].join(", ") || (ent.spellcastingAbility ? "More hit points and spells" : "More hit points");

/* ----- What it brings ----- */

function drawNews (session, state, {done}) {
	const {character, sheet, books} = session;
	const {numbers, features, choices: news} = compareSheets(state.before, sheet);
	const asked = state.asked ??= new Set();
	for (const {id} of news) asked.add(id);
	const choices = sheet.choices.filter(it => asked.has(it.id));
	const row = character.levels.at(-1);
	const {ent, level} = sheet.classes.find(it => it.ref === row.class) ?? {};
	const left = choices.filter(it => it.missing).length;
	const back = () => {
		session.ui.levelUp = null;
		session.change(levelDown);
	};
	return [
		[
			h("header", {class: "level-up-head"},
				h("h1", {}, `${ent?.name ?? "Level"} ${level ?? sheet.level}`),
				h("button", {type: "button", class: "text-button", onclick: back}, "Take this level back"),
			),
			character.levels.length > 1 && drawHitPoints(session, {row, index: character.levels.length - 1, faces: books.get("class", row.class)?.hd?.faces ?? 8}),
			!!choices.length && h("section", {class: "sub-step"},
				h("header", {}, h("h2", {}, "To choose"), h("span", {class: `progress ${left ? "" : "is-done"}`}, left ? `${left} left` : [icon("check"), "All chosen"])),
				h("div", {class: "choice-group"}, choices.map(it => drawChoice(it, session))),
			),
			!!features.length && h("section", {class: "sub-step"},
				h("header", {}, h("h2", {}, "New")),
				h("div", {class: "choice-group about"}, features.map(it => drawFeature(session, it, features.length <= 3))),
			),
			h("footer", {class: "step-foot"},
				sheet.level < MAX_LEVEL ? h("button", {type: "button", class: "button", onclick: () => { session.ui.levelUp = null; session.onChange({isTyping: false}); scrollTo(0, 0); }}, "Another level") : h("span"),
				h("button", {type: "button", class: "button main", onclick: done}, left ? "Choose the rest later" : "Done", icon("open")),
			),
		],
		[
			h("h2", {}, "What changes"),
			h("dl", {class: "changes"}, numbers.map(({name, from, to}) => h("div", {}, h("dt", {}, name), h("dd", {}, from !== null && h("span", {}, from, icon("open")), h("b", {}, to))))),
		],
	];
}

function drawHitPoints (session, {row, index, faces}) {
	const {mod} = session.sheet.abilities.con;
	const isRolled = row.hp != null;
	const set = hp => session.change(({levels}) => {
		if (hp === null) delete levels[index].hp;
		else levels[index].hp = hp;
	});
	const roll = () => rollDice(`1d${faces}`).total;
	return h("section", {class: "sub-step"},
		h("header", {}, h("h2", {}, "Hit points")),
		h("div", {class: "choice-group"},
			h("div", {class: "hp-ways"}, segments([["average", `Average of a d${faces}: ${averageOf(faces)}`], ["rolled", `Roll a d${faces}`]], isRolled ? "rolled" : "average", how => { if (how === "rolled") set(roll()); else set(null); }, {key: "hp"}), h("span", {class: "hint"}, `${row.hp ?? averageOf(faces)} ${signed(mod).replace(/^./, "$& ")} Constitution`)),
			isRolled && h("div", {class: "hp-rolls"}, hitPointInput(session, {row, index, faces}), h("button", {type: "button", class: "button", onclick: () => set(roll())}, "Roll again")),
		),
	);
}
