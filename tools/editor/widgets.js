import {CUSTOM, blockName, blockText, clone, isObject, isSame, newBlock, setBlockName, setBlockText} from "./fields.js";
import {allTypes, getType} from "./types/index.js";
import {describeGroup, getGroups, newSpellList} from "./spells.js";
import {drawSpellList} from "./spell-lists.js";
import {h, icon, iconButton, menuButton, pAskText, pTell, suggest} from "./dom.js";
import {pPickBlocks, pPickEntries} from "./pickers.js";
import {pSavePicture} from "./store.js";
import {pictureEntry, pictureUrl, withoutTags} from "./text.js";
import {colored, symbol} from "./symbols.js";

/**
 * The controls that draw the fields of fields.js.
 * Each widget is (spec, value, set, ctx) => element: it shows `value`, and calls `set` with the new one whenever the user changes it.
 * `ctx` is what a form knows about its surroundings:
 *  type, form, database
 *  preview(row)         show another entry in the preview for a moment; null goes back
 *  copySection(section), resetSection(section)
 *  addSpellList(place)  only in a form that has spell lists
 */

const SNIPPETS = [
	["Dice roll", "{@dice 1d6}"],
	["Damage roll", "{@damage 2d6}"],
	["Scaling damage (spell)", "{@scaledamage 2d6|1-9|1d6}"],
	["Saving throw DC", "{@dc 13}"],
	["Melee attack", "{@atk mw} {@hit 4} to hit, reach 5 ft., one target. {@h}5 ({@damage 1d6 + 2}) slashing damage."],
	["Ranged attack", "{@atk rw} {@hit 4} to hit, range 80/320 ft., one target. {@h}5 ({@damage 1d6 + 2}) piercing damage."],
];
const FORMATS = [
	["Bold", "{@b text}"],
	["Italic", "{@i text}"],
	["Bullet list", "\n- First item\n- Second item\n"],
	["Heading", "\n## Heading\n"],
];
const LINKS = [["a condition", ["condition", "disease", "status"]], ["a spell", ["spell"]], ["an item", ["item", "baseitem", "itemGroup"]], ["a creature", ["monster"]], ["something else", null]];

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
	const url = await pAskText({title: "Picture from a web link", label: "Web address of the picture", placeholder: "https://", yes: "Use picture"});
	if (!url) return null;
	if (/^https?:\/\/[^\s()]+$/.test(url)) return url;
	await pTell("Not a web link", "Use a full web address starting with https://, without spaces or brackets.");
	return null;
}

const pictureChoices = onPick => [
	["From a file...", async () => onPick(await pPickPicture())],
	["From a web link...", async () => onPick(await pAskPictureLink())],
];

const siteUrl = url => /^https?:/.test(url) ? url : new URL(`../../${url}`, import.meta.url).href;
const thumbnail = url => url ? h("img", {class: "thumbnail", src: siteUrl(url), alt: "", loading: "lazy"}) : h("span", {class: "thumbnail"}, icon("picture"));

// ----- Lists of values -----

/** Text for a value that isn't plain text, such as {resist: ["fire"], note: "while in dim light"}. */
function describe (val) {
	if (!isObject(val)) return withoutTags(String(val));
	const {preNote, prefix, special, note, tag, ...rest} = val;
	return [preNote, prefix, Object.values(rest).find(Array.isArray)?.map(describe).join(", "), tag, special, note && withoutTags(note)].filter(Boolean).join(" ");
}

/** [value, label] pairs that contain what was typed, the ones that start with it first. */
function matching (options, typed) {
	const at = label => label.toLowerCase().indexOf(typed.toLowerCase());
	return options.filter(([, label]) => at(label) >= 0).sort(([, a], [, b]) => typed ? Math.sign(at(a)) - Math.sign(at(b)) : 0);
}

/** "fire, cold" is two values, but "bludgeoning, piercing and slashing from non-magical weapons" is one. */
function splitTyped (txt) {
	const parts = txt.split(",").map(it => it.trim()).filter(Boolean);
	return parts.every(it => it.split(/\s+/).length <= 4) ? parts : [txt.trim()];
}

// ----- Widgets -----

function textInput (spec, value, set, props = {}) {
	return h("input", {type: "text", value, placeholder: spec.placeholder ?? (spec.hint ? `e.g. ${spec.hint}` : ""), spellcheck: false, autocomplete: "off", ariaLabel: spec.label, oninput: evt => set(evt.target.value), ...props});
}

const widgets = {
	text: (spec, value, set) => textInput(spec, value, set),

	number: (spec, value, set) => textInput(spec, value, set, {inputMode: "decimal", class: "number"}),

	choice: (spec, value, set) => {
		const select = h("select", {ariaLabel: spec.label, onchange: () => set(clone(spec.options[select.selectedIndex][0]))}, spec.options.map(([, label]) => h("option", {}, label)));
		select.selectedIndex = spec.options.findIndex(([v]) => isSame(v, value));
		return select;
	},

	/** Text that can be picked from a list too. */
	combo: (spec, value, set) => {
		const front = h("span", {class: "combo-symbol"});
		const input = textInput({placeholder: "Pick or type", ...spec}, value, val => change(val), {class: "has-options"});
		const change = val => {
			set(val);
			front.replaceChildren(symbol(spec.symbols, val) ?? "");
		};
		suggest(input, typed => matching(spec.options, typed).map(([, label]) => ({
			content: [symbol(spec.symbols, label), label],
			pick: () => { input.value = label; change(label); },
		})));
		front.replaceChildren(symbol(spec.symbols, value) ?? "");
		return h("div", {class: "combo"}, front, input);
	},

	/** Any number of values as chips, picked from a list or typed. With `makeItem` they are {name, bonus} instead of plain values. */
	list: (spec, value, set, ctx) => {
		const used = spec.used ? ctx.database.getUsed(ctx.type.prop, spec.used) : [];
		const options = [...spec.options, ...used.filter(it => !spec.options.some(([v]) => isSame(v, it))).map(it => [it, withoutTags(it)])];
		const valueOf = item => spec.makeItem ? item.name : item;
		const labelOf = val => options.find(([v]) => isSame(v, val))?.[1] ?? describe(val);
		const has = val => value.some(it => isSame(valueOf(it), val));
		const box = h("div", {class: "picked", onclick: evt => { if (evt.target === box) input.focus(); }});
		let editing = -1; // the chip whose text is in the input

		const change = list => {
			value = list;
			editing = -1;
			input.value = "";
			set(value);
			drawChips();
		};
		const put = vals => {
			const items = vals.filter((it, i) => !has(it) && vals.indexOf(it) === i).map(it => spec.makeItem ? spec.makeItem(it, ctx.form.values) : clone(it));
			change(editing < 0 ? [...value, ...items] : value.toSpliced(editing, 1, ...items));
		};
		/** Use what was typed: an option if it is one, else the text itself. */
		const commit = () => {
			const txt = input.value.trim();
			if (!txt && editing < 0) return;
			const was = editing;
			if (was >= 0 && txt === value[was]) { change(value); return; }
			put((was < 0 ? splitTyped(txt) : [txt]).filter(Boolean).map(it => options.find(([, label]) => label.toLowerCase() === it.toLowerCase())?.[0] ?? it));
		};
		const input = h("input", {
			type: "text",
			class: "has-options",
			placeholder: value.length ? "Add more" : "Pick or type",
			ariaLabel: `Add to ${spec.label.toLowerCase()}`,
			spellcheck: false,
			autocomplete: "off",
			onblur: commit,
		});
		suggest(input, typed => editing >= 0 ? [] : matching(options.filter(([v]) => !has(v)), typed).map(([val, label]) => ({
			content: [symbol(spec.symbols, label), label],
			pick: () => { input.value = ""; put([val]); },
			isMore: true,
		})));
		input.addEventListener("keydown", evt => { if (evt.key === "Enter") { evt.preventDefault(); commit(); } });
		input.addEventListener("commit", commit);

		const drawChips = () => {
			input.placeholder = value.length ? "Add more" : "Pick or type";
			box.querySelectorAll(".pick").forEach(it => it.remove());
			input.before(...value.map((item, i) => {
				const val = valueOf(item);
				const label = labelOf(val);
				const isEditable = typeof val === "string" && !spec.makeItem;
				return colored(h("span", {class: `pick${i === editing ? " is-editing" : ""}`},
					symbol(spec.symbols, label),
					isEditable
						? h("button", {type: "button", class: "pick-name", title: "Change", onclick: () => { editing = i; input.value = val; drawChips(); input.focus(); }}, label)
						: h("span", {class: "pick-name"}, label),
					spec.makeItem && textInput({label: `${label} bonus`}, item.bonus, bonus => { value = value.with(i, {...value[i], bonus}); set(value); }, {class: "pick-bonus"}),
					iconButton("close", `Remove ${label}`, () => change(value.toSpliced(i, 1))),
				), spec.symbols, label);
			}));
		};
		box.append(input);
		drawChips();
		return box;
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

	entries: (spec, value, set, ctx) => {
		const area = h("textarea", {value, ariaLabel: spec.label || "Text", oninput: () => set(area.value)});
		const insert = (snippet, from = area.selectionStart, to = area.selectionEnd) => {
			area.focus();
			area.setRangeText(snippet, from, to, "end");
			area.dispatchEvent(new Event("input"));
		};
		/** Turn the selected text into a link, or insert one. */
		const pLink = async props => {
			const [from, to] = [area.selectionStart, area.selectionEnd];
			const selected = area.value.slice(from, to);
			const types = props ? props.map(getType) : allTypes().filter(it => it.canLink);
			const picked = await pPickEntries(ctx, {title: "Link to...", types, search: selected.trim(), yes: "Insert link"});
			if (!picked) return;
			const {row} = picked[0];
			const isLowerCase = LINKS[0][1].includes(row.type.prop); // conditions are written like any other word
			insert(ctx.database.getLink(row, selected || (isLowerCase ? row.name.toLowerCase() : row.name)), from, to);
		};
		const toItems = list => list.map(([label, snippet]) => [label, () => insert(snippet)]);
		return h("div", {class: "entries"},
			area,
			h("div", {class: "entries-bar"},
				h("span", {class: "hint"}, "Blank line: new paragraph · \"- \": bullet · \"## \": heading"),
				menuButton([icon("link"), "Link"], () => LINKS.map(([label, props]) => [`To ${label}...`, () => pLink(props)]), {class: "text-button"}),
				menuButton(["Insert", icon("down")], () => [
					...toItems(SNIPPETS),
					null,
					...toItems(FORMATS),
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
	group: (spec, value, set, ctx) => h("div", {class: "group"}, spec.parts.map(it => {
		const input = draw(it, value[it.id], val => {
			value = {...value, [it.id]: val};
			set(value);
		}, ctx);
		if (["check", "checks"].includes(it.widget)) return input; // these label themselves
		return h(it.widget === "list" ? "div" : "label", {class: `part${it.isWide ? " is-full" : ""}${it.isGrow ? " is-grow" : ""}${it.isShort ? " is-short" : ""}`}, it.label && h("span", {class: "label"}, it.label), input);
	})),

	/** A list of named blocks of text. */
	blocks: (spec, value, set, ctx) => cards({
		value,
		set,
		title: block => withoutTags(blockName(block) || "(unnamed)"),
		summary: block => {
			const txt = blockText(block);
			return txt === null ? "Uses formatting the form can't show" : withoutTags(txt.split("\n")[0]);
		},
		drawBody: (block, onEdit, buttons) => [
			h("div", {class: "block-bar"},
				blockName(block) === null ? note() : textInput({label: "Name"}, blockName(block), val => { setBlockName(block, val); onEdit(); }, {class: "block-name", placeholder: "Name"}),
				buttons,
			),
			blockText(block) === null ? note() : widgets.entries({label: "Text"}, blockText(block), val => { setBlockText(block, val); onEdit(); }, ctx),
		],
		drawAdd: add => [
			h("button", {type: "button", class: "text-button", onclick: () => add([newBlock()])}, icon("add"), "Add"),
			h("button", {type: "button", class: "text-button", onclick: async () => add(await pPickBlocks(ctx, spec.id) ?? [])}, icon("copy"), `From another ${ctx.type.label.toLowerCase()}...`),
			ctx.addSpellList && h("button", {type: "button", class: "text-button", onclick: () => ctx.addSpellList(spec.id)}, icon("sparkle"), "Spell list..."),
		],
	}),

	/** Spell lists: which spells, how often, and where the site shows them. */
	spellLists: (spec, value, set, ctx) => cards({
		value,
		set,
		open: value.length - 1,
		title: list => withoutTags(list.name ?? ""),
		summary: list => getGroups(list).map(it => `${describeGroup(it)}: ${it.spells.length}`).join(" · "),
		drawBody: (list, onEdit, buttons) => drawSpellList({list, onEdit, buttons, spec, ctx, draw}),
		drawAdd: () => h("button", {type: "button", class: "text-button", onclick: () => ctx.addSpellList("action")}, icon("add"), "Add a spell list"),
	}),
};

/**
 * A list of things with a name. Each opens to edit it; one is open at a time.
 *  title(item), summary(item)
 *  drawBody(item, onEdit, buttons)  what an open one shows. It changes the item itself, and then calls `onEdit`.
 *  drawAdd(add)                     the buttons below the list; `add` takes a list of new items
 */
function cards ({value, set, open = -1, title, summary, drawBody, drawAdd}) {
	const el = h("div", {class: "blocks"});
	const change = (list, nowOpen) => {
		value = list;
		open = nowOpen;
		set(list);
		drawList();
	};
	const move = (i, d) => change(value.with(i, value[i + d]).with(i + d, value[i]), i + d);
	const add = items => {
		if (!items.length) return;
		change([...value, ...items], value.length);
		el.querySelector(".block-name")?.select();
	};
	const drawCard = (item, i) => {
		const isOpen = i === open;
		const [name, text] = [h("strong"), h("span", {class: "block-text"})];
		const update = () => { name.textContent = title(item); text.textContent = summary(item); };
		update();
		return h("div", {class: `block${isOpen ? " is-open" : ""}`},
			h("button", {type: "button", class: "block-head", ariaExpanded: String(isOpen), onclick: () => { open = isOpen ? -1 : i; drawList(); }}, icon("open"), name, text),
			isOpen && h("div", {class: "block-body"}, drawBody(item, () => { update(); set(value); }, [
				iconButton("up", "Move up", () => move(i, -1), {disabled: i === 0}),
				iconButton("down", "Move down", () => move(i, 1), {disabled: i === value.length - 1}),
				iconButton("remove", "Remove", () => change(value.toSpliced(i, 1), -1)),
			])),
		);
	};
	const drawList = () => el.replaceChildren(...value.map(drawCard), h("div", {class: "add-bar"}, [drawAdd(add)].flat().filter(Boolean)));
	drawList();
	return el;
}

const note = () => h("p", {class: "kept"}, "This uses options the form can't show. It is kept as it is; edit it as JSON.");

const draw = (spec, value, set, ctx) => widgets[spec.widget](spec, value, set, ctx);

// ----- Forms -----

/** The whole form. `onChange` runs after every change. */
export function drawForm (ctx, onChange) {
	const {type, form} = ctx;
	const set = id => val => {
		form.values[id] = val;
		onChange(id);
	};
	/** A field's input, or a note if the form can't show its value. */
	const drawInput = it => {
		if (form.values[it.id] !== CUSTOM) return draw(it, form.values[it.id], set(it.id), ctx);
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
	const isSelfLabelled = it => ["group", "checks", "list", "entries", "picture", "pictures", "blocks", "spellLists"].includes(it.widget) || form.values[it.id] === CUSTOM;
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
			body.addEventListener("click", () => setTimeout(() => update(false))); // blocks added or removed
			const lists = fields.find(it => it.widget === "spellLists");
			if (lists && form.values[lists.id] !== CUSTOM) {
				ctx.addSpellList = place => {
					const ability = lists.bestAbility(form.values);
					const name = type.getCallNames({...form.orig, name: form.values.name || "creature"})[0];
					set(lists.id)([...form.values[lists.id], newSpellList({name, ability, displayAs: place, ...lists.suggest(ability, form.values)})]);
					current = lists;
					update(true);
				};
			}
			update(true);
			return h("div", {}, h("div", {class: "segments", role: "tablist"}, tabs), body);
		},
	};

	return h("div", {class: "form"}, type.sections.map(it => {
		const isFilled = it.fields.some(fld => !isSame(form.values[fld.id], fld.blank));
		const body = [it.hint && h("p", {class: "hint"}, it.hint), layouts[it.layout ?? "grid"](it)];
		const more = menuButton(icon("more"), () => [
			[`Copy from another ${type.label.toLowerCase()}...`, () => ctx.copySection(it)],
			["Undo changes in this section", () => ctx.resetSection(it)],
		], {class: "icon-button", title: `${it.title}: more`, ariaLabel: `${it.title}: more`});
		return it.isFolded
			? h("details", {class: "section", open: isFilled}, h("summary", {class: "section-head"}, icon("open"), h("h2", {}, it.title), more), body)
			: h("section", {class: "section"}, h("div", {class: "section-head"}, h("h2", {}, it.title), more), body);
	}));
}
