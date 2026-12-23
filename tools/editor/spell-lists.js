import {CASTING_ABILITY_OPTIONS, USES, describeGroup, getGroups, getNumber, getUse, makeSpell, parseSpell, setAbility, setGroups, setNumber} from "./spells.js";
import {entriesToText, textToEntries} from "../shared/text.js";
import {getType} from "./types/index.js";
import {h, icon, iconButton, menuButton, pAskText} from "../shared/dom.js";
import {pPickEntries} from "./pickers.js";

/** One of a creature's spell lists: its numbers, its introduction, and groups of spells by how often they can be cast. */

const NEW_GROUPS = [
	{use: "will"},
	{use: "daily", count: 3, isEach: true},
	{use: "daily", count: 2, isEach: true},
	{use: "daily", count: 1, isEach: true},
	{use: "daily", count: 3, isEach: false},
	{use: "cantrips"},
	...Array.from({length: 9}, (_, i) => ({use: "slots", level: i + 1, count: Math.max(1, 4 - Math.floor(i / 2))})),
];
const DEFAULTS = {
	recharge: {count: 5},
	cantrips: {level: undefined, count: undefined},
	slots: {level: 1, count: 3},
};
const numbers = (from, to, label = String) => Array.from({length: to - from + 1}, (_, i) => [from + i, label(from + i)]);

/** The spell a link points to, as a key: {@spell Fireball|XPHB} -> fireball|xphb */
function spellKey (link) {
	const [name, source] = link.slice("{@spell ".length, -1).split("|");
	return `${name.trim()}|${source?.trim() || "PHB"}`.toLowerCase();
}

/** `draw` draws any widget (see widgets.js). */
export function drawSpellList ({list, onEdit, buttons, spec, ctx, draw}) {
	const [numbersEl, groupsEl, introEl] = [h("div", {class: "group"}), h("div", {class: "spell-groups"}), h("div")];
	let groups = getGroups(list);
	let known = null; // every spell, once they are read

	const part = (label, input, className = "") => h("label", {class: `part ${className}`}, h("span", {class: "label"}, label), input);
	const choice = (label, options, value, set) => draw({widget: "choice", label, options}, value, set);

	// ----- Numbers and introduction -----

	const drawNumbers = () => numbersEl.replaceChildren(
		part("Shown under", choice("Shown under", spec.places, list.displayAs ?? "trait", place => {
			if (place === "trait") delete list.displayAs;
			else list.displayAs = place;
			onEdit();
		})),
		part("Ability", choice("Ability", CASTING_ABILITY_OPTIONS, list.ability ?? null, ability => {
			setAbility(list, ability);
			if (ability) for (const [id, num] of Object.entries(spec.suggest(ability, ctx.form.values))) setNumber(list, id, num);
			drawNumbers();
			drawIntro();
			onEdit();
		})),
		...[["dc", "Save DC"], ["hit", "Attack bonus"]].filter(([id]) => getNumber(list, id) !== null).map(([id, label]) => part(label, draw({widget: "number", label}, getNumber(list, id), val => {
			if (!/^\d+$/.test(val.trim())) return;
			setNumber(list, id, val.trim());
			drawIntro();
			onEdit();
		}), "is-short")),
	);

	const drawIntro = () => {
		const txt = entriesToText(list.headerEntries);
		introEl.replaceChildren(h("span", {class: "label"}, "Introduction"), txt === null
			? h("p", {class: "kept"}, "This uses formatting the form can't show. It is kept as it is.")
			: draw({widget: "entries", label: "Introduction"}, txt, val => { list.headerEntries = textToEntries(val); drawNumbers(); onEdit(); }, ctx));
	};

	// ----- Groups of spells -----

	const change = () => {
		groups = getGroups(setGroups({}, groups)); // merges equal ones, and sorts them as the site does
		setGroups(list, groups.filter(it => it.spells.length));
		drawGroups();
		onEdit();
	};
	const setSpell = (group, i, ...spells) => { group.spells = group.spells.toSpliced(i, 1, ...spells); change(); };

	const drawSpell = (group, spell, i) => {
		const parsed = parseSpell(spell);
		const found = parsed.link && known?.get(spellKey(parsed.link));
		const isMissing = !!(parsed.link && known && !found);
		const setLevel = level => setSpell(group, i, makeSpell({...parsed, level}));
		const levels = found?.ent.level ? numbers(found.ent.level + 1, 9) : [];
		return h("span", {class: `pick${isMissing ? " is-missing" : ""}`},
			menuButton([parsed.name, parsed.level && h("small", {}, `level ${parsed.level}`), parsed.note && h("small", {}, parsed.note)], () => [
				...(parsed.link ? [
					...(levels.length ? [["Cast at its own level", () => setLevel(null)], ...levels.map(([level]) => [`Cast at level ${level}`, () => setLevel(level)]), null] : []),
					["Note...", async () => {
						const note = await pAskText({title: parsed.name, label: "Note", value: parsed.note, placeholder: "e.g. self only"});
						if (note !== null) setSpell(group, i, makeSpell({...parsed, note}));
					}],
				] : []),
				...groups.filter(it => it !== group).map(it => [`Move to: ${describeGroup(it)}`, () => { it.spells.push(spell); setSpell(group, i); }]),
			], {class: "pick-name", title: isMissing ? "There is no spell with this name and book" : found ? `${found.name}, ${found.info.toLowerCase()} (${ctx.database.getSource(found.source).name})` : ""}),
			iconButton("close", `Remove ${parsed.name}`, () => setSpell(group, i)),
		);
	};

	const pAddSpells = async group => {
		const picked = await pPickEntries(ctx, {types: [getType("spell")], title: `Add spells: ${describeGroup(group).toLowerCase()}`, isMulti: true, yes: "Add"});
		if (!picked) return;
		group.spells.push(...picked.map(({row}) => makeSpell({link: ctx.database.getLink(row)})));
		change();
	};

	const drawGroup = group => {
		const {per, isShareable} = getUse(group.use);
		const set = values => { Object.assign(group, values); change(); };
		return h("div", {class: "spell-group"},
			h("div", {class: "spell-group-head"},
				per && choice("Uses", group.use === "recharge" ? numbers(2, 6) : numbers(1, Math.max(10, group.count)), group.count, count => set({count})),
				choice("How often", USES.map(it => [it.id, it.label]), group.use, use => set({count: group.count ?? 1, isEach: group.isEach ?? true, ...DEFAULTS[use], use})),
				isShareable && choice("Who uses them up", [[true, "for each spell"], [false, "shared by all of these"]], group.isEach, isEach => set({isEach})),
				group.use === "slots" && [
					choice("Spell level", numbers(1, 9, it => `Level ${it}`), group.level, level => set({level, lower: undefined})),
					choice("Slots", [[null, "at will"], ...numbers(1, Math.max(9, group.count ?? 0), it => `${it} slot${it > 1 ? "s" : ""}`)], group.count, count => set({count})),
				],
				h("span", {class: "spacer"}),
				iconButton("remove", "Remove this group", () => { groups = groups.filter(it => it !== group); change(); }),
			),
			h("div", {class: "picked-chips"},
				group.spells.map((spell, i) => drawSpell(group, spell, i)),
				h("button", {type: "button", class: "text-button", onclick: () => pAddSpells(group)}, icon("add"), "Add spells"),
			),
		);
	};

	const isSameUse = (a, b) => ["use", "count", "isEach", "level"].every(k => a[k] === b[k] || (k === "count" && a.use === "slots"));
	const drawGroups = () => groupsEl.replaceChildren(
		...groups.map(drawGroup),
		menuButton([icon("add"), "Add a group"], () => NEW_GROUPS.filter(it => !groups.some(group => isSameUse(it, group))).map(it => [
			describeGroup(it),
			() => { groups.push({...it, spells: []}); change(); },
		]), {class: "text-button"}),
	);

	drawNumbers();
	drawGroups();
	drawIntro();
	ctx.database.pGetRows(["spell"]).then(rows => {
		known = new Map(rows.map(row => [`${row.ent.name}|${row.source}`.toLowerCase(), row]));
		drawGroups();
	});
	return [
		h("div", {class: "block-bar"}, draw({widget: "text", label: "Name"}, list.name, val => { list.name = val.trim(); onEdit(); }), buttons),
		numbersEl,
		groupsEl,
		list.hidden?.length && h("p", {class: "hint"}, "The site doesn't list these spells separately, because the introduction names them."),
		introEl,
	];
}
