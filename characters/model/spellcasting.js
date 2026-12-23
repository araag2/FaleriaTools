import {calculate} from "./bonuses.js";
import {matchesFilter} from "./choices.js";
import {ABILITY_NAMES, SLOTS, atLevel, casterLevel, pactSlots} from "./rules.js";

/**
 * The spells of a character: its slots, the spells to pick for each class, and the ones it has.
 * `sheet` has the abilities and `prof`; `sum(target, ...parts)` adds the bonuses to a number, and `evaluate(formula)` works one out.
 */
export function readSpellcasting (reader, sheet, sum, evaluate) {
	const casters = reader.classes.map(cls => {
		const ent = [cls.ent, cls.subclass].find(it => it?.casterProgression || it?.spellcastingAbility);
		return ent && {...cls, caster: ent, casterId: ent === cls.ent ? cls.id : `${cls.id}/${ent.shortName}|${ent.source}`};
	}).filter(Boolean);

	const slots = getSlots(casters);
	const pactClass = casters.find(it => it.caster.casterProgression === "pact");
	const pact = pactClass ? pactSlots(pactClass.level) : null;
	const highest = Math.max(slots.length, pact?.level ?? 0);

	const numbers = ability => {
		const mod = sheet.abilities[ability]?.mod ?? 0;
		return {
			ability,
			attack: sum("spell.attack", ["Proficiency", sheet.prof], [ABILITY_NAMES[ability], mod]),
			dc: sum("spell.dc", ["Base", 8], ["Proficiency", sheet.prof], [ABILITY_NAMES[ability], mod]),
		};
	};

	const sources = [];
	const granted = reader.spells.filter(it => !it.spellLevel || it.spellLevel <= highest);
	for (const it of casters) {
		const picked = pickSpells(it, reader, sheet);
		if (!picked) continue;
		const own = granted.filter(grant => grant.id === it.casterId || grant.id.startsWith(`${it.id}/`));
		own.forEach(grant => granted.splice(granted.indexOf(grant), 1));
		sources.push({id: it.id, casterId: it.casterId, label: it.ent.name, ...numbers(it.caster.spellcastingAbility ?? "int"), ...picked, spells: collect(reader, it.id, [...picked.spells, ...own], evaluate)});
	}
	for (const id of new Set(granted.map(it => it.id))) {
		const list = granted.filter(it => it.id === id);
		sources.push({id, label: list[0].from, ...numbers(list[0].ability ?? sources[0]?.ability ?? bestMental(sheet)), spells: collect(reader, id, list, evaluate)});
	}
	return {sources, slots, pact};
}

const bestMental = sheet => ["int", "wis", "cha"].sort((a, b) => sheet.abilities[b].score - sheet.abilities[a].score)[0];

/** Several classes that cast share their slots, each counting for a part of its levels. A warlock's are separate. */
function getSlots (casters) {
	const levels = casters.map(it => casterLevel(it.caster.casterProgression, it.level));
	const real = levels.filter(([alone]) => alone);
	return SLOTS[Math.min(20, real.length === 1 ? real[0][0] : real.reduce((total, [, shared]) => total + shared, 0))];
}

/** "<$level$> / 2 + <$int_mod$>", as the books write it, as a formula of ours. */
const toFormula = txt => txt.replace(/<\$level\$>/g, "class").replace(/<\$(\w+)_mod\$>/g, "$1");

/** The choices of cantrips and spells of a class. Null while it can't cast yet. */
function pickSpells (cls, reader, sheet) {
	const {caster, level, ent, id, casterId} = cls;
	const [own] = casterLevel(caster.casterProgression, level);
	const highest = caster.casterProgression === "pact" ? pactSlots(level).level : SLOTS[own]?.length ?? 0;
	const cantrips = atLevel(caster.cantripProgression, level);
	if (!highest && !cantrips) return null;

	const extra = reader.extraSpells.filter(it => it.id === casterId || it.id.startsWith(`${id}/`));
	const refs = new Set(extra.map(it => it.ref && reader.books.get("spell", it.ref)).filter(Boolean));
	const isInList = spell => reader.books.classesOf(spell).has(ent.name.toLowerCase()) || refs.has(spell) || extra.some(it => it.filter && matchesFilter(spell, it.filter, reader.books));
	const choose = (key, label, count, isLike, more = {}) => count > 0
		? reader.choose({id: `${casterId}/${key}`, step: "spells", from: ent.name, label, kind: "spell", count, options: () => reader.spellOptions({isLike: it => isLike(it) && isInList(it)}), ...more})
		: [];
	const isCastable = it => it.level > 0 && it.level <= highest;

	const spells = choose("cantrips", "Cantrips", cantrips, it => it.level === 0).map(ref => ({ref, mode: "known"}));
	const known = atLevel(caster.spellsKnownProgression, level);
	const lookup = name => name === "class" ? level : sheet.abilities[name]?.mod;
	const prepared = caster.preparedSpellsProgression ? atLevel(caster.preparedSpellsProgression, level) : caster.preparedSpells ? Math.max(1, calculate(toFormula(caster.preparedSpells), lookup)) : 0;
	if (known) spells.push(...choose("spells", "Spells", known, isCastable).map(ref => ({ref, mode: "known"})));
	if (caster.spellsKnownProgressionFixed) {
		const inBook = caster.spellsKnownProgressionFixed.slice(0, level).reduce((a, b) => a + b, 0);
		const book = choose("spellbook", "Spellbook", inBook, isCastable, {canExceed: true});
		const isPrepared = choose("prepared", "Prepared spells", prepared, isCastable, {options: () => reader.spellOptions({refs: book})});
		spells.push(...book.map(ref => ({ref, mode: "book", isPrepared: isPrepared.includes(ref)})));
	} else if (prepared && highest) spells.push(...choose("prepared", "Prepared spells", prepared, isCastable).map(ref => ({ref, mode: "prepared"})));

	// The highest spells of a warlock, each cast once per long rest
	for (const [atClassLevel, given] of Object.entries(caster.spellsKnownProgressionFixedByLevel ?? {})) {
		if (Number(atClassLevel) > level) continue;
		for (const [spellLevel, count] of Object.entries(given)) {
			spells.push(...choose(`arcanum/${spellLevel}`, `Level ${spellLevel} spell`, count, it => it.level === Number(spellLevel)).map(ref => ({ref, mode: "innate", use: {max: "1", per: "long"}})));
		}
	}
	return {highest, spells, cantrips, known, prepared};
}

/** The spells themselves, by level and name, each once. A spell with uses of its own gets an id for them. */
function collect (reader, id, list, evaluate) {
	const readUse = ({ref, use}, ent) => use?.max ? {...use, id: `spell/${id}/${ref}`, name: ent.name, max: evaluate(use.max === "pb" ? "prof" : use.max)} : use;
	const out = new Map();
	for (const it of list) {
		const ent = reader.books.get("spell", it.ref);
		if (!ent && reader.books.isLoaded("spell")) reader.missing.push({kind: "spell", ref: it.ref});
		if (ent && !out.has(ent)) out.set(ent, {...it, ent, level: ent.level, use: readUse(it, ent)});
	}
	return [...out.values()].sort((a, b) => a.level - b.level || a.ent.name.localeCompare(b.ent.name));
}

/**
 * The dice of a spell, from its text: {dice: "8d6", type: "fire", isHealing}, or null. Cantrips grow with the character's level, others with
 * the level of the slot, and healing often adds the ability modifier.
 */
export function readSpellDice ({entries, entriesHigherLevel, level: spellLevel, scalingLevelDice, miscTags, damageInflict}, level, mod, slotLevel = spellLevel) {
	const text = JSON.stringify(entries ?? []);
	const scaling = [scalingLevelDice].flat()[0]?.scaling;
	const isHealing = !damageInflict && !!miscTags?.includes("HL");
	const reached = scaling && Object.keys(scaling).map(Number).filter(it => it <= Math.max(level, 1));
	const dice = scaling ? scaling[Math.max(...reached)] : (/\{@damage ([^|}]+)/.exec(text) ?? (isHealing ? /\{@dice ([^|}]+)/.exec(text) : null))?.[1];
	if (!dice) return null;
	const [, base, more] = /\{@scale(?:damage|dice) ([^|;}]+)\|[^|}]*\|(\d*d\d+)[|}]/.exec(JSON.stringify(entriesHigherLevel ?? [])) ?? [];
	const grown = base === dice && slotLevel > spellLevel ? growBy(dice, more, slotLevel - spellLevel) : dice;
	const plus = isHealing && /spellcasting ability modifier/.test(text) ? mod : 0;
	return {dice: `${grown}${plus ? ` ${plus < 0 ? "−" : "+"} ${Math.abs(plus)}` : ""}`, type: damageInflict?.length === 1 ? damageInflict[0] : null, isHealing};
}

/** "8d6" with "1d6" more, twice: "10d6". Other dice are added at the end. */
function growBy (dice, more, times) {
	const [count, faces] = more.split("d").map(it => Number(it || 1));
	const [, first, rest] = new RegExp(`^(\\d*)d${faces}\\b(.*)$`).exec(dice) ?? [];
	return first === undefined ? `${dice} + ${count * times}d${faces}` : `${Number(first || 1) + count * times}d${faces}${rest}`;
}
