import {CUSTOM, blockName, blockText, clone, isSame, newBlock, setBlockName, setBlockText} from "./fields.js";
import {h, icon, iconButton, menuButton, pAsk, pTell} from "./dom.js";
import {pSavePicture} from "./store.js";
import {pictureEntry, pictureUrl} from "./text.js";

/**
 * The controls that draw the fields of fields.js.
 * Each widget is (spec, value, set) => element: it shows `value`, and calls `set` with the new one whenever the user changes it.
 */

const SNIPPETS = [
	["Dice roll", "{@dice 1d6}"],
	["Damage roll", "{@damage 2d6}"],
	["Scaling damage (spell)", "{@scaledamage 2d6|1-9|1d6}"],
	["Saving throw DC", "{@dc 13}"],
	["Melee attack", "{@atk mw} {@hit 4} to hit, reach 5 ft., one target. {@h}5 ({@damage 1d6 + 2}) slashing damage."],
	["Ranged attack", "{@atk rw} {@hit 4} to hit, range 80/320 ft., one target. {@h}5 ({@damage 1d6 + 2}) piercing damage."],
	null,
	["Link to a condition", "{@condition poisoned}"],
	["Link to a spell", "{@spell fireball}"],
	["Link to an item", "{@item longsword}"],
	["Link to a creature", "{@creature goblin}"],
	["Link to this book", "{@spell Name|SOURCE}"],
	null,
	["Bold", "{@b text}"],
	["Italic", "{@i text}"],
	["Bullet list", "\n- First item\n- Second item\n"],
	["Heading", "\n## Heading\n"],
];

// ----- Pictures -----

/** Let the user pick a picture file; gives its address on the site, or null. */
const pPickPicture = () => new Promise(resolve => {
	const input = h("input", {type: "file", accept: ".png,.jpg,.jpeg,.webp,.gif,.svg"});
	input.oncancel = () => resolve(null);
	input.onchange = () => resolve(pSavePicture(input.files[0]).catch(async e => {
		await pTell("Can't use this picture", e.message);
		return null;
	}));
	input.click();
});

async function pAskPictureLink () {
	const answer = await pAsk({
		title: "Picture from a web link",
		input: {label: "Web address of the picture", placeholder: "https://"},
		buttons: [["", "Cancel"], ["add", "Use picture", "main"]],
	});
	if (!answer?.text) return null;
	if (/^https?:\/\/[^\s()]+$/.test(answer.text)) return answer.text;
	await pTell("Not a web link", "Use a full web address starting with https://, without spaces or brackets.");
	return null;
}

const pictureChoices = onPick => [
	["From a file...", async () => onPick(await pPickPicture())],
	["From a web link...", async () => onPick(await pAskPictureLink())],
];

const siteUrl = url => /^https?:/.test(url) ? url : new URL(`../../${url}`, import.meta.url).href;
const thumbnail = url => url ? h("img", {class: "thumbnail", src: siteUrl(url), alt: "", loading: "lazy"}) : h("span", {class: "thumbnail"}, icon("picture"));

// ----- Widgets -----

function textInput (spec, value, set, props = {}) {
	return h("input", {type: "text", value, placeholder: spec.hint ? `e.g. ${spec.hint}` : "", spellcheck: false, autocomplete: "off", ariaLabel: spec.label, oninput: evt => set(evt.target.value), ...props});
}

const widgets = {
	text: textInput,

	number: (spec, value, set) => textInput(spec, value, set, {inputMode: "decimal", class: "number"}),

	choice: (spec, value, set) => {
		const select = h("select", {ariaLabel: spec.label, onchange: () => set(clone(spec.options[select.selectedIndex][0]))}, spec.options.map(([, label]) => h("option", {}, label)));
		select.selectedIndex = spec.options.findIndex(([v]) => isSame(v, value));
		return select;
	},

	check: (spec, value, set) => h("label", {class: "check"}, h("input", {type: "checkbox", checked: value, onchange: evt => set(evt.target.checked)}), h("span", {}, spec.label)),

	/** Any number of options, as chips that switch on and off. */
	checks: (spec, value, set) => {
		const on = new Set(value);
		return h("div", {class: "chips"}, spec.options.map(([v, label]) => h("label", {class: "chip"},
			h("input", {
				type: "checkbox",
				checked: on.has(v),
				onchange: evt => {
					on[evt.target.checked ? "add" : "delete"](v);
					set(spec.options.map(([it]) => it).filter(it => on.has(it)));
				},
			}),
			label)));
	},

	entries: (spec, value, set) => {
		const area = h("textarea", {value, ariaLabel: spec.label || "Text", oninput: () => set(area.value)});
		const insert = snippet => {
			area.focus();
			area.setRangeText(snippet, area.selectionStart, area.selectionEnd, "end");
			area.dispatchEvent(new Event("input"));
		};
		return h("div", {class: "entries"},
			area,
			h("div", {class: "entries-bar"},
				h("span", {class: "hint"}, "Blank line: new paragraph · \"- \": bullet · \"## \": heading"),
				menuButton(["Insert", icon("down")], () => [
					...SNIPPETS.map(it => it && [it[0], () => insert(it[1])]),
					null,
					...pictureChoices(url => url && insert(`\n\n![](${url})\n\n`)).map(([label, action]) => [`Picture: ${label.toLowerCase()}`, action]),
				], {class: "text-button"}),
			),
		);
	},

	/** One picture: {url}, or {url: "", from} while it shows another creature's. */
	picture: (spec, value, set) => {
		const el = h("div", {class: "picture"});
		const draw = () => el.replaceChildren(
			thumbnail(value.url),
			h("span", {class: "picture-name"}, value.url ? value.url.split("/").at(-1) : value.from ? `Shows ${value.from}` : "None"),
			menuButton([value.url || value.from ? "Change" : "Add", icon("down")], () => [
				...pictureChoices(url => url && change({url})),
				...(value.url || value.from ? [null, ["Remove", () => change({url: ""}), {isDanger: true}]] : []),
			], {class: "text-button"}),
		);
		const change = val => {
			value = val;
			set(val);
			draw();
		};
		draw();
		return el;
	},

	/** Any number of pictures with captions, as entries of the site. */
	pictures: (spec, value, set) => {
		const el = h("div", {class: "pictures"});
		const change = list => {
			value = list;
			set(list);
			draw();
		};
		const move = (i, d) => change(value.with(i, value[i + d]).with(i + d, value[i]));
		const draw = () => el.replaceChildren(
			...value.map((ent, i) => h("div", {class: "picture"},
				thumbnail(pictureUrl(ent)),
				h("input", {
					type: "text",
					value: ent.title ?? "",
					placeholder: "Caption",
					ariaLabel: "Caption",
					oninput: evt => {
						const {title, ...rest} = value[i];
						const txt = evt.target.value.trim();
						value = value.with(i, txt ? {...rest, title: txt} : rest);
						set(value);
					},
				}),
				iconButton("up", "Move up", () => move(i, -1), {disabled: i === 0}),
				iconButton("down", "Move down", () => move(i, 1), {disabled: i === value.length - 1}),
				iconButton("remove", "Remove", () => change(value.toSpliced(i, 1))),
			)),
			menuButton([icon("add"), "Add a picture"], () => pictureChoices(url => url && change([...value, pictureEntry(url)])), {class: "text-button"}),
		);
		draw();
		return el;
	},

	/** Several inputs side by side. */
	group: (spec, value, set) => h("div", {class: "group"}, spec.parts.map(it => {
		const input = draw(it, value[it.id], val => {
			value = {...value, [it.id]: val};
			set(value);
		});
		if (["check", "checks"].includes(it.widget)) return input; // these label themselves
		return h("label", {class: `part${it.isGrow ? " is-grow" : ""}${it.isShort ? " is-short" : ""}`}, it.label && h("span", {class: "label"}, it.label), input);
	})),

	/** A list of named blocks of text. Each opens to edit it; one is open at a time. */
	blocks: (spec, value, set) => {
		const el = h("div", {class: "blocks"});
		let open = -1;
		const change = (list, nowOpen = open) => {
			value = list;
			open = nowOpen;
			set(list);
			drawList();
		};
		const move = (i, d) => change(value.with(i, value[i + d]).with(i + d, value[i]), i + d);

		const drawBlock = (block, i) => {
			const name = h("strong", {}, title(block));
			const summary = h("span", {class: "block-text"}, firstLine(block));
			const isOpen = i === open;
			const edit = (setter, val) => {
				setter(block, val);
				name.textContent = title(block);
				summary.textContent = firstLine(block);
				set(value);
			};
			return h("div", {class: `block${isOpen ? " is-open" : ""}`},
				h("button", {type: "button", class: "block-head", ariaExpanded: String(isOpen), onclick: () => { open = isOpen ? -1 : i; drawList(); }}, icon("open"), name, summary),
				isOpen && h("div", {class: "block-body"},
					h("div", {class: "block-bar"},
						blockName(block) === null ? note() : textInput({label: "Name"}, blockName(block), val => edit(setBlockName, val), {class: "block-name", placeholder: "Name"}),
						iconButton("up", "Move up", () => move(i, -1), {disabled: i === 0}),
						iconButton("down", "Move down", () => move(i, 1), {disabled: i === value.length - 1}),
						iconButton("remove", "Remove", () => change(value.toSpliced(i, 1), -1)),
					),
					blockText(block) === null ? note() : widgets.entries({label: "Text"}, blockText(block), val => edit(setBlockText, val)),
				),
			);
		};
		const drawList = () => el.replaceChildren(
			...value.map(drawBlock),
			h("button", {
				type: "button",
				class: "text-button",
				onclick: () => {
					change([...value, newBlock()], value.length);
					el.querySelector(".block-name")?.select();
				},
			}, icon("add"), "Add"),
		);
		drawList();
		return el;
	},
};

/** Text without the site's {@tags}, for summaries. */
const withoutTags = txt => txt
	.replace(/\{@atk ([^{}]*)\}/g, (_, kinds) => `${kinds.includes("m") ? "Melee" : "Ranged"} attack:`)
	.replace(/\{@hit (\d+)\}/g, "+$1")
	.replace(/\{@h\}/g, "Hit: ")
	.replace(/\{@recharge ?(\d?)\}/g, (_, from) => `(Recharge ${from && from !== "6" ? `${from}–6` : "6"})`)
	.replace(/\{@\w+ ([^|{}]*)[^{}]*\}/g, "$1");

const firstLine = block => {
	const txt = blockText(block);
	return txt === null ? "Uses formatting the form can't show" : withoutTags(txt.split("\n")[0]);
};
const title = block => withoutTags(blockName(block) || "(unnamed)");

const note = () => h("p", {class: "kept"}, "This uses options the form can't show. It is kept as it is; edit it as JSON.");

const draw = (spec, value, set) => widgets[spec.widget](spec, value, set);

// ----- Forms -----

/** The whole form. `onChange` runs after every change. */
export function drawForm (type, form, onChange) {
	const set = id => val => {
		form.values[id] = val;
		onChange(id);
	};
	/** A field's input, or a note if the form can't show its value. */
	const drawInput = it => {
		if (form.values[it.id] !== CUSTOM) return draw(it, form.values[it.id], set(it.id));
		const el = h("div", {class: "kept"},
			h("span", {}, "Uses options the form can't show. Kept as it is."),
			h("button", {
				type: "button",
				class: "text-button",
				onclick: () => {
					set(it.id)(clone(it.blank));
					el.replaceWith(drawInput(it));
				},
			}, "Replace"),
		);
		return el;
	};
	const isSelfLabelled = it => ["group", "checks", "entries", "picture", "pictures", "blocks"].includes(it.widget) || form.values[it.id] === CUSTOM;
	const drawField = it => h(isSelfLabelled(it) ? "div" : "label", {class: `field${it.isWide || it.widget === "entries" ? " is-wide" : ""}`},
		(it.widget !== "group" || it.isLabelled || form.values[it.id] === CUSTOM) && h("span", {class: "label"}, it.label),
		drawInput(it),
		it.hint && ["group", "picture"].includes(it.widget) && h("span", {class: "hint"}, it.hint),
	);

	const layouts = {
		grid: ({fields}) => h("div", {class: "fields"}, fields.map(drawField)),

		/** A card per ability, with its score, modifier and save. */
		abilities: ({fields}) => {
			const save = fields.find(it => it.id === "save");
			const hasSaves = form.values.save !== CUSTOM;
			return h("div", {}, h("div", {class: "abilities"}, save.parts.map(({id: ab}) => {
				const score = fields.find(it => it.id === ab);
				const modifier = h("span", {class: "modifier"});
				const update = () => {
					const num = parseInt(form.values[ab]);
					const mod = Math.floor((num - 10) / 2);
					modifier.textContent = isNaN(num) ? "" : mod < 0 ? `−${-mod}` : `+${mod}`;
				};
				update();
				return h("div", {class: "ability"},
					h("span", {class: "label"}, score.label, modifier),
					form.values[ab] === CUSTOM ? drawInput(score) : textInput(score, form.values[ab], val => { set(ab)(val); update(); }, {class: "score", inputMode: "numeric"}),
					hasSaves && h("label", {class: "ability-save"}, h("span", {}, "Save"), textInput({label: `${score.label} save`}, form.values.save[ab], val => set("save")({...form.values.save, [ab]: val}))),
				);
			})), !hasSaves && drawField(save));
		},

		/** One field at a time, chosen with tabs that count what they hold. */
		tabs: ({fields}) => {
			const count = it => form.values[it.id] === CUSTOM ? "…" : form.values[it.id].length || "";
			let current = fields.find(count) ?? fields[0];
			const body = h("div");
			const tabs = fields.map(it => h("button", {type: "button", role: "tab", onclick: () => { current = it; update(true); }}, it.label, h("span", {class: "count"})));
			const update = isNew => {
				tabs.forEach((tab, i) => {
					tab.ariaSelected = String(fields[i] === current);
					tab.lastChild.textContent = count(fields[i]);
				});
				if (isNew) body.replaceChildren(drawInput(current));
			};
			body.addEventListener("click", () => update(false)); // blocks added or removed
			update(true);
			return h("div", {}, h("div", {class: "segments", role: "tablist"}, tabs), body);
		},
	};

	return h("div", {class: "form"}, type.sections.map(it => {
		const isFilled = it.fields.some(fld => !isSame(form.values[fld.id], fld.blank));
		const body = [it.hint && h("p", {class: "hint"}, it.hint), layouts[it.layout ?? "grid"](it)];
		return it.isFolded
			? h("details", {class: "section", open: isFilled}, h("summary", {}, icon("open"), h("h2", {}, it.title)), body)
			: h("section", {class: "section"}, h("h2", {}, it.title), body);
	}));
}
