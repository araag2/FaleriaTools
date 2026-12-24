import {bubble, h, icon, menuButton, pAskText, toast} from "../../tools/shared/dom.js";
import {colorField, paint} from "../looks.js";
import {glyph, portrait} from "../view.js";
import {nameOf} from "./library.js";
import {groupFighters, hasTag} from "../model/encounter/library.js";
import {difficultyMark} from "./difficulty.js";
import {drawHitPointBar} from "../hit-points.js";
import {isTouched} from "../model/encounter/turns.js";
import {layout} from "./layout.js";
import {numberOf} from "../model/creatures.js";
import {savedNote} from "../files.js";
import {tokenOf} from "./token.js";

/** One encounter in the list, from outside: who is in it, how the fight stands, its folder and its tags. */

/** Do something with a way back. */
export async function pDo (promise, txt) {
	const undo = await promise;
	toast(txt, ["Undo", undo]);
}

export const drawTag = ({name, color}, ...more) => paint(h("span", {class: "effect is-tag"}, name, more), color);
const tagButton = ({name, color}, props) => paint(h("button", {type: "button", class: "effect is-tag", ...props}, name), color);

/* ----- What can be done with it ----- */

const goesTo = folder => folder ? `is in “${folder}”` : "is in no folder";
export const pMoveTo = (library, id, folder) => pDo(library.pMove(id, folder), `${nameOf(library.get(id))} ${goesTo(folder)}.`);

export async function pAskFolder (library, parent = "") {
	const name = await pAskText({title: parent ? `New folder in “${parent}”` : "New folder", label: "Name", placeholder: "Such as Act 1, or Random encounters", yes: "Make it"});
	return name ? library.addFolder(name, parent) : "";
}

const listPlaces = (library, {folder, id}) => [
	...folder ? [["In no folder", () => pMoveTo(library, id, "")]] : [],
	...library.folders.map(({path, name, depth}) => [h("span", {style: `padding-left: ${depth * 14}px`}, name), () => pMoveTo(library, id, path), {isCurrent: path === folder}]),
	null,
	[[icon("add"), "New folder..."], async () => { const path = await pAskFolder(library); if (path) pMoveTo(library, id, path); }],
];

/** The menu of an encounter. */
export function menuOf (library, record, go) {
	const {encounter} = record;
	const {id} = encounter;
	const name = nameOf(record);
	return [
		["Open", () => go("encounter", id)],
		["Duplicate", () => library.pDuplicate(id)],
		["Move to a folder", listPlaces(library, encounter)],
		isTouched(encounter) && ["Reset the fight", () => pDo(library.pReset(id), `Everyone in ${name} is as before the fight.`)],
		["Export as a file", () => library.pExport(id)],
		null,
		["Delete", () => pDo(library.pDelete(id), `${name} was deleted.`), {isDanger: true}],
	];
}

/* ----- Tags ----- */

/** Pick some of those there are, or make a new one. */
function askTag (library, id, anchor) {
	bubble(anchor, (close, again) => {
		const {encounter} = library.get(id);
		const list = h("div", {class: "effect-lists"});
		const input = h("input", {type: "text", placeholder: "Type a new tag, or pick one", ariaLabel: "Tag", maxLength: 30, autocomplete: "off"});
		const put = async tag => {
			await library.pAddTag(id, tag);
			again();
		};
		const draw = () => {
			const typed = input.value.trim();
			const found = library.tags.filter(it => it.name.toLowerCase().includes(typed.toLowerCase()));
			const isNew = !!typed && !library.tags.some(it => it.name.toLowerCase() === typed.toLowerCase());
			list.replaceChildren(...[
				found.length > 0 && h("div", {class: "effects"}, found.map(tag => {
					const isOn = hasTag(encounter, tag.name);
					return tagButton(tag, {ariaPressed: `${isOn}`,
						onclick: async () => {
							if (!isOn) return put(tag);
							await library.pTakeTag(id, tag.name);
							again();
						}});
				})),
				isNew && colorField(`Pick a color for “${typed}”`, null, color => put({name: typed, color})),
				!typed && !found.length && h("p", {class: "hint"}, "Such as Boss, Session 12 or Ready"),
			].filter(Boolean));
		};
		input.oninput = draw;
		input.onkeydown = evt => {
			if (evt.key !== "Enter") return;
			evt.preventDefault();
			if (!input.value.trim()) return close();
			(list.querySelector(".is-tag") ?? list.querySelector(".swatch"))?.click();
		};
		draw();
		return [input, list];
	}, {class: "effect-box"});
}

/** Change one, everywhere that it is. */
function openTag (library, id, name, anchor) {
	let now = name;
	bubble(anchor, (close, again) => {
		const tag = library.tags.find(it => it.name === now);
		if (!tag) return [];
		const change = async more => {
			now = more.name ?? now;
			await library.pChangeTag(tag.name, more);
			again();
		};
		const finish = (promise, txt) => {
			close();
			pDo(promise(), txt);
		};
		return [
			h("header", {}, h("input", {type: "text", class: "effect-title", value: tag.name, ariaLabel: "Name", maxLength: 30, onchange: evt => { const typed = evt.target.value.trim(); if (typed && typed !== tag.name) change({name: typed}); }})),
			colorField("", tag.color, color => change({color})),
			tag.count > 1 && h("p", {class: "hint"}, `${tag.count} encounters have this tag. Its name and color change for all of them.`),
			h("div", {class: "buttons"},
				tag.count > 1 && h("button", {type: "button", class: "button danger", onclick: () => finish(() => library.pDeleteTag(tag.name), `The tag “${tag.name}” is gone.`)}, "Delete it for all"),
				h("button", {type: "button", class: "button", onclick: () => finish(() => library.pTakeTag(id, tag.name), `The tag “${tag.name}” is off.`)}, "Take it off"),
			),
		];
	}, {class: "effect-box is-one"});
}

/* ----- The preview ----- */

const SIDES = [
	["Monsters", it => it.side === "foe" && !it.isReserve],
	["On the party's side", it => it.side === "ally" && !it.isReserve],
	["In reserve", it => it.isReserve],
	["The party", it => it.side === "party" && !it.isReserve],
];

const ratingOf = ({ent}) => ent?.cr?.cr ?? ent?.cr;

/** `isHurt` is whether anyone is: until then, there is no need to compare. */
function drawGroup ({base, count, down, ac, hp, left, one}, isHurt) {
	const rating = one.hero ? null : ratingOf(one);
	const facts = [rating && `CR ${rating}`, ...one.isMissing ? ["Not in the books"] : [`AC ${ac}`, (!isHurt || count > 1) && `${one.hp} HP`], one.isMinion && (count > 1 ? "minions" : "minion"), one.isChanged && "changed", down > 0 && (count > 1 ? `${down} down` : "down")].filter(Boolean).join(" · ");
	return h("li", {class: down === count ? "is-down" : ""},
		tokenOf({...one, name: base}, "preview"),
		h("span", {class: "group-name"}, h("strong", {}, count > 1 && h("b", {}, `${count} × `), base), h("small", {class: "hint"}, facts)),
		isHurt && h("span", {class: "group-hp", title: count > 1 ? "Hit points of all together" : "Hit points"}, h("span", {}, h("b", {}, left), ` / ${hp}`), drawHitPointBar(left, hp)),
	);
}

function drawFighters (library, record) {
	const table = library.tableOf(record);
	if (!table) return h("p", {class: "hint"}, "Reading the books...");
	const groups = groupFighters(table);
	if (!groups.length) return h("p", {class: "hint"}, "Nobody is in it yet.");
	const isHurt = groups.some(it => it.left < it.hp);
	const mark = difficultyMark(table.fighters);
	return [mark && h("p", {class: "preview-difficulty"}, mark, h("span", {class: "hint"}, "for the party in it")), ...SIDES.map(([title, test]) => {
		const some = groups.filter(test).sort((a, b) => (numberOf(ratingOf(b.one)) || 0) - (numberOf(ratingOf(a.one)) || 0));
		const count = some.reduce((sum, it) => sum + it.count, 0);
		return some.length > 0 && h("section", {}, h("h3", {}, title, h("small", {class: "hint"}, count)), h("ul", {class: "groups"}, some.map(it => drawGroup(it, isHurt))));
	})];
}

/** `isPanel` is for a phone, where the panel shows the name. */
export function drawPreview (library, record, go, {isPanel = false} = {}) {
	const {encounter} = record;
	const {id, name, folder, tags, combat} = encounter;
	return [
		h("header", {},
			!isPanel && h("input", {"type": "text", "class": "name-input", "value": name, "placeholder": "Name this encounter", "ariaLabel": "Name", "maxLength": 80, "data-key": `preview/${id}/name`, "oninput": evt => { const {value} = evt.target; library.pChange(id, it => { it.name = value; }, {isTyping: true}); }}),
			h("div", {class: "preview-do"},
				h("button", {"type": "button", "class": "button main", "data-key": "preview/open", "onclick": () => go("encounter", id)}, glyph("swords"), combat ? `Continue in round ${combat.round}` : "Open"),
				!!isTouched(encounter) && h("button", {"type": "button", "class": "button", "data-key": "preview/reset", "title": "Everyone as before the fight", "onclick": () => pDo(library.pReset(id), `Everyone in ${nameOf(record)} is as before the fight.`)}, "Reset"),
				menuButton(icon("more"), () => menuOf(library, record, go), {"class": "icon-button", "title": "More", "ariaLabel": "More", "data-key": "preview/more"}),
			),
		),
		h("div", {class: "preview-place"},
			menuButton([glyph(folder ? "folder-open" : "folder"), folder ? folder.replaceAll("/", " / ") : "No folder"], () => listPlaces(library, encounter), {"class": "effect is-folder", "title": "Move it to another folder", "data-key": "preview/folder"}),
			tags.map(tag => tagButton(tag, {"title": "Change this tag", "data-key": `preview/tag/${tag.name}`, "onclick": evt => openTag(library, id, tag.name, evt.currentTarget)})),
			h("button", {"type": "button", "class": "text-button", "data-key": "preview/add-tag", "onclick": evt => askTag(library, id, evt.currentTarget)}, icon("add"), "Tag"),
		),
		drawFighters(library, record),
		h("p", {class: "hint"}, savedNote(record)),
	];
}
