import {h} from "../../tools/shared/dom.js";
import {symbol} from "../../tools/shared/symbols.js";
import {showDetails, showEntry, showNumber} from "../details.js";
import {RESTS} from "../model/bonuses.js";
import {COINS, isArmor, isSameSlot, isShield, isWeapon} from "../model/equipment.js";
import {setUsed, toggleOn, toggleWorn} from "../model/play.js";
import {ABILITIES, sentence} from "../model/rules.js";
import {bookName, spellLevelName, toText} from "../texts.js";
import {glyph, signed} from "../view.js";

/** The cards of the sheet: {title, isShown, draw}. */

/** Points to tap: the filled ones are left. More than a few become a number with − and +. */
function drawUses (max, used, set, label) {
	if (max === Infinity) return h("span", {class: "hint"}, "No limit");
	const left = Math.max(0, max - used);
	if (max <= 6) {
		return h("span", {class: "pips", role: "group", ariaLabel: `${label}: ${left} of ${max} left`}, Array.from({length: max}, (_, i) => h("button", {
			"type": "button", "class": "pip", "ariaPressed": `${i < left}`, "title": i < left ? "Use" : "Get back", "data-key": `${label}/${i}`, "onclick": () => set(i < left ? used + 1 : used - 1),
		})));
	}
	const step = (txt, by, isOff) => h("button", {"type": "button", "class": "step-button", "ariaLabel": by > 0 ? "Use one" : "Get one back", "disabled": isOff, "data-key": `${label}/${by}`, "onclick": () => set(used + by)}, txt);
	return h("span", {class: "counter"}, step("−", 1, !left), h("b", {}, left), h("small", {}, `/ ${max}`), step("+", -1, !used));
}

const lines = list => h("div", {class: "lines"}, list);
const line = (...children) => h("div", {class: "line"}, children);
const nameButton = (name, note, onclick) => h("button", {type: "button", class: "line-main", onclick}, h("span", {}, name), note && h("small", {}, note));

const showFeature = feature => showDetails({title: feature.name, subtitle: [feature.from, feature.level && `level ${feature.level}`, feature.book && bookName(feature.book)].filter(Boolean).join(" · "), content: toText(feature.entries)});

function showAttack (attack, item) {
	const {hit, damage} = attack;
	const part = (title, total) => h("section", {class: "attack-part"}, h("h3", {}, title), h("ul", {class: "number-parts"}, total.parts.map(([from, val]) => h("li", {}, h("span", {}, from), h("b", {}, signed(val))))));
	const numbers = h("div", {class: "attack-parts"}, part(`${signed(hit.value)} to hit`, hit), part(`${attack.dice} ${attack.damageType ?? ""}`, damage));
	if (item) showEntry("item", item, {before: numbers});
	else showDetails({title: attack.name, content: numbers});
}

/** What proficiencies and the like are called, in the order they are shown. */
const GRANTS = [["armor", "Armor"], ["weapon", "Weapons"], ["mastery", "Weapon masteries"], ["tool", "Tools"], ["language", "Languages"], ["darkvision", "Darkvision"], ["blindsight", "Blindsight"], ["tremorsense", "Tremorsense"], ["truesight", "Truesight"], ["resist", "Resistances"], ["immune", "Immunities"], ["conditionImmune", "Condition immunities"], ["vulnerable", "Vulnerabilities"]];
const SENSES = ["darkvision", "blindsight", "tremorsense", "truesight"];

/** The kinds of features, in the order they are shown. */
const KINDS = [["class", "optionalfeature"], ["race"], ["background"], ["feat"], ["aspiration"], ["own"]];

export const CARDS = {
	abilities: {
		title: "Abilities",
		draw: ({sheet}) => h("div", {class: "abilities"}, ABILITIES.map(([id, name]) => {
			const {score, mod, total} = sheet.abilities[id];
			const save = sheet.saves[id];
			return h("div", {class: "ability"},
				h("button", {type: "button", class: "ability-main", onclick: () => showNumber(name, total, {isPlain: true})}, h("span", {}, name), h("b", {}, signed(mod)), h("small", {}, score)),
				h("button", {type: "button", class: `ability-save ${save.isProficient ? "is-proficient" : ""}`, title: save.isProficient ? "Proficient" : null, onclick: () => showNumber(`${name} saving throw`, save.total)}, "Save ", h("b", {}, signed(save.total.value))),
			);
		})),
	},
	skills: {
		title: "Skills",
		draw: ({sheet}) => [
			h("div", {class: "skills"}, Object.entries(sheet.skills).map(([name, {ability, rank, total}]) => h("button", {type: "button", class: "skill", onclick: () => showNumber(sentence(name), total)},
				h("span", {class: `rank is-${rank}`, title: ["Not proficient", "Proficient", "Expertise"][rank]}),
				symbol("skill", name),
				h("span", {class: "skill-name"}, sentence(name)),
				h("small", {}, ability.toUpperCase()),
				h("b", {}, signed(total.value)),
			))),
			h("div", {class: "passives"}, Object.entries(sheet.passives).map(([name, total]) => h("button", {type: "button", onclick: () => showNumber(`Passive ${name}`, total, {isPlain: true})}, h("b", {}, total.value), h("span", {}, `Passive ${name}`)))),
		],
	},
	attacks: {
		title: "Attacks",
		draw: ({sheet}) => lines(sheet.attacks.map(it => {
			const item = sheet.items.find(({id}) => id === it.id);
			return line(
				nameButton(it.name, [it.range, it.mastery].filter(Boolean).join(" · "), () => showAttack(it, item)),
				h("b", {class: "roll"}, signed(it.hit.value)),
				h("span", {class: "roll is-damage"}, it.dice, symbol("damage", it.damageType) ?? it.damageType, it.twoHanded && h("small", {}, `${it.twoHanded} with two hands`)),
			);
		})),
	},
	uses: {
		title: "Limited uses",
		isShown: ({sheet}) => !!sheet.resources.length,
		draw: session => lines(session.sheet.resources.map(it => {
			const feature = session.sheet.features.find(({id}) => id === it.id) ?? null;
			const isOn = session.character.state.on.includes(it.id);
			const rest = RESTS.find(([id]) => id === it.per)?.[1] ?? "";
			return line(
				nameButton(it.name, [it.die, it.unit, it.per !== "never" && rest].filter(Boolean).join(" · "), () => feature ? showFeature(feature) : showEntry("item", session.sheet.items.find(({id}) => id === it.id))),
				feature?.isSwitch && h("input", {"type": "checkbox", "class": "switch", "checked": isOn, "title": isOn ? "On" : "Off", "ariaLabel": `${it.name} is on`, "data-key": `${it.id}/on`, "onchange": () => session.change(character => toggleOn(character, it.id))}),
				drawUses(it.max, session.character.state.uses[it.id] ?? 0, count => session.change(character => setUsed(character, it, count)), it.name),
			);
		})),
	},
	spells: {
		title: "Spells",
		isShown: ({sheet}) => !!sheet.spellcasting.sources.length,
		draw: ({sheet, books}) => {
			if (!books.isLoaded("spell")) return h("p", {class: "hint"}, "Loading the spells...");
			const {sources, slots, pact} = sheet.spellcasting;
			const levels = [...new Set(sources.flatMap(it => it.spells.map(spell => spell.level)))].sort((a, b) => a - b);
			return [
				sources.map(it => h("div", {class: "caster"}, h("strong", {}, it.label), h("button", {type: "button", onclick: () => showNumber("Spell save DC", it.dc, {isPlain: true})}, "Save DC ", h("b", {}, it.dc.value)), h("button", {type: "button", onclick: () => showNumber("Spell attack", it.attack)}, "Attack ", h("b", {}, signed(it.attack.value))))),
				levels.map(level => h("div", {class: "spell-level"},
					h("h3", {}, level ? spellLevelName(level) : "Cantrips", !!slots[level - 1] && h("small", {}, `${slots[level - 1]} slots`), pact?.level === level && h("small", {}, `${pact.count} pact slots`)),
					h("div", {class: "names"}, sources.flatMap(it => it.spells).filter(it => it.level === level).map(it => h("button", {type: "button", onclick: () => showEntry("spell", it.ent)}, it.ent.name))),
				)),
			];
		},
	},
	items: {
		title: "Items",
		draw: session => {
			const {sheet, books} = session;
			if (!books.isLoaded("item") && !session.character.items) return h("p", {class: "hint"}, "Loading the items...");
			const coins = COINS.filter(([id]) => sheet.coins[id]);
			const isWearable = it => isArmor(it) || isShield(it) || isWeapon(it) || it.reqAttune || it.bonuses;
			// What can be worn or held comes first, the rest is only named
			const others = sheet.items.filter(it => !isWearable(it));
			return [
				lines(sheet.items.filter(isWearable).map(it => line(
					nameButton(it.name, it.count > 1 ? `× ${it.count}` : "", () => showEntry("item", it)),
					h("button", {"type": "button", "class": "wear", "ariaPressed": `${it.isWorn}`, "data-key": `${it.name}/worn`, "onclick": () => session.change(character => toggleWorn(character, sheet, it.id, isSameSlot))}, isWeapon(it) ? it.isWorn ? "In hand" : "Hold" : it.isWorn ? "Worn" : "Wear"),
				))),
				!!others.length && h("div", {class: "names"}, others.map(it => h("button", {type: "button", onclick: () => showEntry("item", it)}, it.name, it.count > 1 && h("small", {}, `× ${it.count}`)))),
				!sheet.items.length && h("p", {class: "hint"}, "Nothing yet."),
				!!coins.length && h("div", {class: "coins"}, glyph("coins"), coins.map(([id]) => h("span", {}, h("b", {}, sheet.coins[id]), ` ${id}`))),
			];
		},
	},
	features: {
		title: "Features",
		draw: ({sheet}) => {
			// A feature that only lets the player pick something makes way for what was picked
			const shown = sheet.features.filter(it => !it.isPlain && !it.isHidden && !sheet.features.some(other => other.kind === "optionalfeature" && other.from === it.name));
			if (!shown.length) return h("p", {class: "hint"}, "Nothing yet.");
			const groupOf = it => it.kind === "feat" ? "Feats" : it.kind === "optionalfeature" ? sheet.classes.find(({id}) => id === it.classId?.split("/").slice(0, 2).join("/"))?.ent.name ?? it.from : it.from;
			const rows = KINDS.flatMap(kinds => shown.filter(it => kinds.includes(it.kind)));
			return [...new Set(rows.map(groupOf))].map(group => h("div", {class: "feature-group"}, h("h3", {}, group), lines(rows.filter(it => groupOf(it) === group).map(it => line(nameButton(it.name, it.kind === "optionalfeature" ? it.from : "", () => showFeature(it)))))));
		},
	},
	proficiencies: {
		title: "Proficiencies and senses",
		draw: ({sheet}) => {
			const rows = GRANTS.map(([kind, label]) => {
				const names = [...new Set(sheet.grants.filter(it => it.kind === kind).map(it => it.filter ? "some others" : it.name))];
				return [label, SENSES.includes(kind) ? names.length && `${Math.max(...names)} ft.` : names.map((it, i) => i ? it : sentence(it)).join(", ")];
			}).filter(([, val]) => val);
			return rows.length ? h("dl", {class: "grants"}, rows.map(([label, val]) => [h("dt", {}, label), h("dd", {}, val)])) : h("p", {class: "hint"}, "Nothing yet.");
		},
	},
};

export const drawCard = (id, session) => h("section", {class: `card card-${id}`}, h("h2", {}, CARDS[id].title), CARDS[id].draw(session));
