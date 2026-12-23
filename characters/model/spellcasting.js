import {calculate} from "./bonuses.js";
import {matchesFilter} from "./choices.js";
import {ABILITY_NAMES, FIRST_RARE_LEVEL, POINT_COSTS, SLOTS, SPELL_POINTS, atLevel, casterLevel, pactSlots} from "./rules.js";
import {featureRules} from "./feature-rules.js";
import {shortDice} from "./dice.js";

/**
 * The spells of a character: its slots or points, the spells to pick for each class, and the ones it has.
 * `sheet` has the abilities and `prof`; `sum(target, ...parts)` adds the bonuses to a number, and `evaluate(formula)` works one out.
 * `bonuses` are what features add to the dice of spells, and `free` the uses with which a spell can be cast without a slot: [{name, use}].
 *
 * What a class does in its own way is in `featureRules.casting`:
 *   schools       the schools its spells are from, and in `free` how many can be from any: {3: 1, 8: 2}
 *   counted       how many of its spells are picked elsewhere, by level
 *   points        it casts with points unless the player wants slots: how many by level of the class
 */
export function readSpellcasting (reader, sheet, {sum, evaluate, bonuses, free}) {
	const casters = reader.classes.map(cls => {
		const ent = [cls.ent, cls.subclass].find(it => it?.casterProgression || it?.spellcastingAbility);
		return ent && {...cls, caster: ent, casterId: ent === cls.ent ? cls.id : `${cls.id}/${ent.shortName}|${ent.source}`};
	}).filter(Boolean);

	const total = getCasterLevel(casters);
	const points = readPoints(casters, total, reader, sum);
	const slots = SLOTS[total];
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
		sources.push({id: it.id, casterId: it.casterId, label: it.ent.name, ...numbers(it.caster.spellcastingAbility ?? "int"), ...picked, spells: collect(reader, it.id, [...picked.spells, ...own], evaluate, free)});
	}
	for (const id of new Set(granted.map(it => it.id))) {
		const list = granted.filter(it => it.id === id);
		sources.push({id, label: list[0].from, ...numbers(list[0].ability ?? sources[0]?.ability ?? bestMental(sheet)), spells: collect(reader, id, list, evaluate, free)});
	}
	return {sources, slots: points ? [] : slots, highest: slots.length, points, pact, bonuses};
}

const bestMental = sheet => ["int", "wis", "cha"].sort((a, b) => sheet.abilities[b].score - sheet.abilities[a].score)[0];

/** Several classes that cast share their slots, each counting for a part of its levels. A warlock's are separate. */
function getCasterLevel (casters) {
	const levels = casters.map(it => casterLevel(it.caster.casterProgression, it.level));
	const real = levels.filter(([alone]) => alone);
	return Math.min(20, real.length === 1 ? real[0][0] : real.reduce((total, [, shared]) => total + shared, 0));
}

export const POINTS_ID = "spell-points";
const castingOf = ({casterId}) => featureRules.casting[casterId.replace(/^class\//, "")];

/**
 * Whether the character casts with points instead of slots, and then how many: something with uses, as in `sheet.resources`.
 * The points that a sorcerer has for other things are in the same pool; `replaces` are the features they come from, which there is no need for then.
 * Next to another class that casts, a sorcerer has the spell points for both together and a point for each level of its own, if that is more.
 */
function readPoints (casters, total, reader, sum) {
	if (!total) return null;
	const real = casters.filter(it => it.caster.casterProgression !== "pact");
	const usual = real.find(it => castingOf(it)?.points);
	const name = usual ? "Sorcery points" : "Spell points";
	const own = reader.features.filter(it => it.uses && it.pool?.includes("Sorcery Point"));
	const add = list => list.reduce((sum, [, value]) => sum + value, 0);
	const [ofFeats, ofLevels] = [true, false].map(isNumber => own.filter(it => (typeof it.uses.max === "number") === isNumber).map(it => [it.name, isNumber ? it.uses.max : it.classLevel]));
	const together = [[`Caster level ${total}`, SPELL_POINTS[total]], ...ofLevels];
	const alone = usual ? [[`${usual.ent.name} ${usual.level}`, castingOf(usual).points[usual.level]]] : [];
	const parts = [...add(alone) >= add(together) ? alone : together, ...ofFeats];
	const highest = SLOTS[total].length;
	const [how] = reader.choose({
		id: "spellcasting/with",
		step: "spells",
		from: (usual ?? real[0]).ent.name,
		label: "Cast spells with",
		kind: "way",
		usual: usual ? "points" : "slots",
		options: () => [
			{value: "slots", label: `Spell slots: ${SLOTS[total].join(", ")} by spell level`},
			{value: "points", label: `${name}: ${add(parts)} for spells of any level you can cast. A spell costs ${POINT_COSTS.slice(1, highest + 1).join(", ")} by its level`},
		],
	});
	if (how !== "points") return null;
	const max = sum("points", ...parts);
	return {id: POINTS_ID, name, per: "long", ...own.some(it => it.uses.short) && {short: own.find(it => it.uses.short).uses.short}, max: Math.max(0, max.value), total: max, pool: ["Spell Point", "Sorcery Point"], replaces: own.map(it => it.id), classId: null};
}

/** What casting with a slot of a level costs in points, and whether that can only be done once per long rest. */
export const costOf = level => ({cost: POINT_COSTS[level], isRare: level >= FIRST_RARE_LEVEL});

/** "<$level$> / 2 + <$int_mod$>", as the books write it, as a formula of ours. */
const toFormula = txt => txt.replace(/<\$level\$>/g, "class").replace(/<\$(\w+)_mod\$>/g, "$1");

/** The choices of cantrips and spells of a class. Null while it can't cast yet. */
function pickSpells (cls, reader, sheet) {
	const {caster, level, ent, id, casterId} = cls;
	const [own] = casterLevel(caster.casterProgression, level);
	const highest = caster.casterProgression === "pact" ? pactSlots(level).level : SLOTS[own]?.length ?? 0;
	const cantrips = atLevel(caster.cantripProgression, level);
	const rules = castingOf(cls);
	if (!highest && !cantrips) return null;

	const extra = reader.extraSpells.filter(it => it.id === casterId || it.id.startsWith(`${id}/`));
	const refs = new Set(extra.map(it => it.ref && reader.books.get("spell", it.ref)).filter(Boolean));
	const isInList = spell => reader.books.classesOf(spell).has(ent.name.toLowerCase()) || refs.has(spell) || extra.some(it => it.filter && matchesFilter(spell, it.filter, reader.books));
	const choose = (key, label, count, isLike, more = {}) => count > 0
		? reader.choose({id: `${casterId}/${key}`, step: "spells", from: ent.name, label, kind: "spell", count, options: () => reader.spellOptions({isLike: it => isLike(it) && isInList(it)}), ...more})
		: [];
	const isCastable = it => it.level > 0 && it.level <= highest;

	const spells = choose("cantrips", "Cantrips", cantrips, it => it.level === 0).map(ref => ({ref, mode: "known"}));
	const known = atLevel(caster.spellsKnownProgression, level) - atLevel(rules?.counted, level);
	const lookup = name => name === "class" ? level : sheet.abilities[name]?.mod;
	const prepared = caster.preparedSpellsProgression ? atLevel(caster.preparedSpellsProgression, level) : caster.preparedSpells ? Math.max(1, calculate(toFormula(caster.preparedSpells), lookup)) : 0;
	const free = atLevel(rules?.free, level);
	if (known) spells.push(...choose("spells", "Spells", known - free, it => isCastable(it) && (!rules?.schools || rules.schools.includes(it.school))).map(ref => ({ref, mode: "known"})));
	if (free) spells.push(...choose("any", "Spells of any school", free, isCastable).map(ref => ({ref, mode: "known"})));
	if (caster.spellsKnownProgressionFixed) {
		const inBook = caster.spellsKnownProgressionFixed.slice(0, level).reduce((a, b) => a + b, 0);
		const book = choose("spellbook", "Spellbook", inBook, isCastable, {canExceed: true});
		const isPrepared = choose("prepared", "Prepared spells", prepared, isCastable, {options: () => reader.spellOptions({refs: book})});
		spells.push(...book.map(ref => ({ref, mode: "book", isPrepared: isPrepared.includes(ref)})));
		for (const {key, label, level: spellLevel, count, use} of reader.features.filter(it => it.classId === id).flatMap(it => it.masters ?? [])) {
			const picked = choose(`mastered/${key}`, label, count, isCastable, {options: () => reader.spellOptions({refs: book}).filter(it => it.ent.level === spellLevel)});
			for (const it of spells) if (picked.includes(it.ref)) Object.assign(it, {use, isPrepared: it.isPrepared || !use.will});
		}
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
function collect (reader, id, list, evaluate, free) {
	const readUse = ({ref, use}, ent) => use?.max ? {...use, id: `spell/${id}/${ref}`, name: ent.name, max: evaluate(use.max === "pb" ? "prof" : use.max)} : use;
	const out = new Map();
	for (const it of list) {
		const ent = reader.books.get("spell", it.ref);
		if (!ent && reader.books.isLoaded("spell")) reader.missing.push({kind: "spell", ref: it.ref});
		if (ent && !out.has(ent)) out.set(ent, {...it, ent, level: ent.level, use: readUse(it, ent) ?? free.find(({name}) => name === ent.name.toLowerCase())?.use ?? null});
	}
	return [...out.values()].sort((a, b) => a.level - b.level || a.ent.name.localeCompare(b.ent.name));
}

/** What features add to the dice of a spell. They count for the spells of their class. */
export const bonusesOn = ({bonuses}, source, spell, books) => bonuses.filter(it => (!it.classId || it.classId.startsWith(source.id)) && (!it.filter || matchesFilter(spell, it.filter, books)));

/**
 * The dice of a spell, from its text: {dice: "8d6", type: "fire", isHealing, times}, or null. Cantrips grow with the character's level, others with
 * the level of the slot, and healing often adds the ability modifier. `times` is how many beams, rays or darts there are, each with these dice.
 */
export function readSpellDice ({entries, entriesHigherLevel, level: spellLevel, scalingLevelDice, miscTags, damageInflict}, level, mod, slotLevel = spellLevel, bonuses = []) {
	const text = JSON.stringify(entries ?? []);
	const scaling = [scalingLevelDice].flat()[0]?.scaling;
	const isHealing = !damageInflict && !!miscTags?.includes("HL");
	const reached = scaling && Object.keys(scaling).map(Number).filter(it => it <= Math.max(level, 1));
	const dice = scaling ? scaling[Math.max(...reached)] : (/\{@damage ([^|}]+)/.exec(text) ?? (isHealing ? /\{@dice ([^|}]+)/.exec(text) : null))?.[1];
	if (!dice) return null;
	const [, base, more] = /\{@scale(?:damage|dice) ([^|;}]+)\|[^|}]*\|(\d*d\d+)[|}]/.exec(JSON.stringify(entriesHigherLevel ?? [])) ?? [];
	const grown = base === dice && slotLevel > spellLevel ? growBy(dice, more, slotLevel - spellLevel) : dice;
	const added = bonuses.filter(it => it.to === (isHealing ? "spell.healing" : "spell.damage"));
	const plus = (isHealing && /spellcasting ability modifier/.test(text) ? mod : 0) + added.reduce((sum, it) => sum + it.value + (it.perLevel ?? 0) * slotLevel, 0);
	const extra = added.filter(it => it.dice).map(it => ` + ${it.dice}`).join("");
	const [, several] = /\b(two|three|four)\b[^.]{0,60}\b(?:darts|rays)\b/.exec(text) ?? [];
	const isMore = /\bone (?:more|additional) (?:dart|ray)\b/.test(JSON.stringify(entriesHigherLevel ?? []));
	const times = /more than one beam/.test(text) ? 1 + BEAMS.filter(it => it <= level).length : several && isMore ? NUMBERS[several] + Math.max(0, slotLevel - spellLevel) : 1;
	const all = `${grown}${extra}${plus ? ` ${plus < 0 ? "-" : "+"} ${Math.abs(plus)}` : ""}`;
	return {dice: added.length ? shortDice(all).replace(/ - /g, " − ") : all.replace(/ - /g, " − "), type: damageInflict?.length === 1 ? damageInflict[0] : null, isHealing, times};
}

/** The levels at which a cantrip such as Eldritch Blast gets another beam. */
const BEAMS = [5, 11, 17];
const NUMBERS = {two: 2, three: 3, four: 4};

/** "8d6" with "1d6" more, twice: "10d6". Other dice are added at the end. */
function growBy (dice, more, times) {
	const [count, faces] = more.split("d").map(it => Number(it || 1));
	const [, first, rest] = new RegExp(`^(\\d*)d${faces}\\b(.*)$`).exec(dice) ?? [];
	return first === undefined ? `${dice} + ${count * times}d${faces}` : `${Number(first || 1) + count * times}d${faces}${rest}`;
}
