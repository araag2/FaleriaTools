import {BUFFS, describeBuff} from "../model/buffs.js";
import {describeRounds, end, roundsOf, spellNameOf} from "../model/lasting.js";
import {areaField, bonusFields, textField} from "./forms.js";
import {entriesOf, factsOf, toText} from "../texts.js";
import {factList, glyph, searchInput} from "../view.js";
import {gainTemporary, startBuff} from "../model/play.js";
import {goBack, showDetails} from "../details.js";
import {h, icon, iconButton, menuButton, toast} from "../../tools/shared/dom.js";
import {drawStepper} from "../uses.js";
import {symbol} from "../../tools/shared/symbols.js";

/** Buffs: what helps or hinders the character for a while. They are turned on from a list, and are shown at the top of the sheet. */

const MAX_NAME = "Maximum hit points";
const LONG_REST = 8 * 600; // in rounds

const spellOf = ({books}, buff) => {
	const name = spellNameOf(buff);
	return name && books.list("spell").find(it => it.name === name);
};

/* ----- Hit points ----- */

/** Raise the maximum until the next long rest, or lower it. 0 takes it back. */
export function setMaximum (character, amount) {
	if (amount) return startBuff(character, {name: MAX_NAME, spell: null, bonuses: [{to: "hp", value: amount}], left: LONG_REST});
	const buff = character.state.buffs.find(it => it.name === MAX_NAME);
	if (buff) end(character, buff.id);
}

function drawHitPoints (session) {
	const {state} = session.character;
	const raised = state.buffs.find(it => it.name === MAX_NAME)?.bonuses[0].value ?? 0;
	const field = (label, now, button, set) => {
		const input = h("input", {type: "text", inputMode: "numeric", autocomplete: "off", placeholder: `${now}`, ariaLabel: label});
		return h("form", {class: "field",
			onsubmit: evt => {
				evt.preventDefault();
				if (/^\s*[+-]?\d{1,4}\s*$/.test(input.value)) session.change(it => set(it, Number(input.value)));
			}}, h("span", {class: "label"}, label), h("span", {class: "buttons"}, input, h("button", {class: "button"}, button)));
	};
	return h("div", {class: "fields"},
		field("Temporary hit points", state.temp, "Gain", (it, amount) => gainTemporary(it, Math.max(0, amount))),
		field("Added to the maximum", raised, "Set", setMaximum),
	);
}

/* ----- One buff ----- */

/** What a buff that is on does, how long it lasts, and changing it. */
export function showBuff (session, id) {
	const find = character => character.state.buffs.find(it => it.id === id);
	const change = fn => session.change(it => fn(find(it)));
	showDetails({
		title: () => find(session.character)?.name ?? "",
		draw: () => {
			const buff = find(session.character);
			if (!buff) return null;
			const spell = spellOf(session, buff);
			const step = by => () => change(it => { it.left = Math.max(1, it.left + by); });
			return [
				h("p", {}, describeBuff(buff) || "It changes no numbers."),
				buff.note && h("p", {class: "own-note"}, buff.note),
				h("div", {class: "buttons item-buttons"},
					buff.left == null
						? [h("span", {class: "hint"}, "Until you end it"), h("button", {type: "button", class: "text-button", onclick: () => change(it => { it.left = 10; })}, "Set a duration")]
						: [drawStepper({value: buff.left, note: buff.left > 10 ? `rounds, ${describeRounds(buff.left)}` : "rounds left", key: "buff/left", less: buff.left > 1 ? step(-1) : null, more: step(1)}), h("button", {type: "button", class: "text-button", onclick: () => change(it => { it.left = null; })}, "Until I end it")],
				),
				h("div", {class: "fields"}, bonusFields(session, "buff/bonuses", buff.bonuses, find)),
				h("div", {class: "buttons item-buttons"}, h("button", {type: "button", class: "button danger", onclick: () => session.change(it => end(it, id))}, "End it")),
				spell && h("div", {class: "about"}, h("h3", {}, "The spell"), factList(factsOf("spell", spell)), toText(entriesOf(spell))),
			];
		},
	});
}

/** The buffs that are on, for the top of the sheet. */
export const buffChips = session => session.character.state.buffs.map(it => h("span", {class: "state-chip is-buff"},
	h("button", {type: "button", title: describeBuff(it) || it.note, onclick: () => showBuff(session, it.id)}, glyph("wand-magic-sparkles"), it.name, it.left != null && h("small", {}, describeRounds(it.left))),
	iconButton("close", `End ${it.name}`, () => session.change(character => end(character, it.id))),
));

/* ----- The list ----- */

/** Make a buff, or change it. It stays in the list to turn on again. */
function showForm (session, id) {
	const find = character => character.buffs.find(it => it.id === id);
	const set = fn => (character, val) => fn(find(character), val);
	const put = key => set((it, val) => { if (val) it[key] = val; else delete it[key]; });
	showDetails({
		title: () => find(session.character)?.name || "Your own buff",
		draw: () => {
			const buff = find(session.character);
			return buff && h("div", {class: "fields"},
				textField(session, "own-buff/name", "Name", buff.name, set((it, val) => { it.name = val; })),
				textField(session, "own-buff/left", "Lasts for (rounds)", buff.left, put("left"), {number: true, placeholder: "Until I end it", title: "10 rounds are a minute, and 600 an hour"}),
				textField(session, "own-buff/temp", "Temporary hit points", buff.temp, put("temp"), {placeholder: "None", title: "A number or dice, such as 1d4 + 4"}),
				bonusFields(session, "own-buff/bonuses", buff.bonuses, find),
				areaField(session, "own-buff/note", "What else it does", buff.note, put("note"), {rows: 2}),
				h("div", {class: "buttons is-wide"},
					h("button", {type: "button", class: "button main", onclick: () => { session.change(it => startBuff(it, find(it))); goBack(); }}, "Turn on"),
					h("button", {type: "button",
						class: "button",
						onclick: () => {
							session.change(it => { it.buffs = it.buffs.filter(own => own.id !== id); });
							toast("The buff was deleted.", ["Undo", () => session.undo()]);
						}}, icon("remove"), "Delete"),
				),
			);
		},
	});
}
function makeOwn (session) {
	const id = crypto.randomUUID();
	session.change(it => { it.buffs.push({id, name: "New buff", spell: null, bonuses: [{to: "ac", value: 1}]}); });
	showForm(session, id);
}

/** `search` is what to look for first. `isMine` is for a spell the character cast itself: its buff ends with the concentration. */
export function showBuffs (session, {search = "", isMine = false} = {}) {
	let typed = search.toLowerCase();
	const list = h("div", {class: "option-rows"});

	const drawRow = buff => {
		const {name, pick, id} = buff;
		const isOwn = !!id;
		const on = session.character.state.buffs.find(it => it.name === name);
		const spell = spellOf(session, buff);
		const left = buff.left ?? buff.rounds ?? roundsOf(spell);
		const start = more => () => session.change(it => {
			const {pick: _, rounds, id: __, ...rest} = buff;
			startBuff(it, {...rest, left, ...more}, {isMine: isMine || (!!spell && it.state.concentration === spell.name)});
		});
		const props = {"class": "button add-button", "data-key": `buff/${name}`};
		return h("div", {class: `option-row ${on ? "is-picked" : ""}`},
			h("button", {type: "button", class: "option-main", onclick: () => isOwn ? showForm(session, id) : on ? showBuff(session, on.id) : showText(buff, spell)},
				h("span", {class: "line-name option-name"}, name, h("small", {}, [describeBuff(buff) || buff.note, describeRounds(left)].filter(Boolean).join(" · "))),
			),
			on
				? h("button", {type: "button", ...props, onclick: () => session.change(it => end(it, on.id))}, "End")
				: pick
					? menuButton(["Turn on", icon("down")], () => pick.map(type => [[symbol("damage", type), type], start({name, resist: [type]})]), props)
					: h("button", {type: "button", ...props, onclick: start()}, "Turn on"),
		);
	};
	const fill = () => {
		const found = [...session.character.buffs, ...BUFFS].filter(it => `${it.name} ${it.spell ?? ""}`.toLowerCase().includes(typed));
		list.replaceChildren(...found.map(drawRow), ...found.length ? [] : [h("p", {class: "hint"}, "Nothing with that name. You can make your own.")]);
	};
	const field = searchInput("Search buffs", search, txt => { typed = txt; fill(); });
	showDetails({
		title: "Buffs",
		subtitle: "What helps or hinders you for a while",
		isWide: true,
		draw: () => {
			fill();
			return [
				drawHitPoints(session),
				h("div", {class: "browse-bar"}, field, h("button", {type: "button", class: "button", onclick: () => makeOwn(session)}, icon("add"), "Make your own")),
				list,
			];
		},
	});
}

/** What a buff in the list does, before it is on. */
const showText = (buff, spell) => showDetails({
	title: buff.name,
	content: [h("p", {}, describeBuff(buff)), buff.note && h("p", {class: "own-note"}, buff.note), spell && [factList(factsOf("spell", spell)), toText(entriesOf(spell))]],
});
