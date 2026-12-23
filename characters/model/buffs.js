import {describeAmount, targetName} from "./bonuses.js";
import {logEvent} from "./round.js";
import {sentence} from "./rules.js";

/**
 * What works on the character for a while: spells, cover, conditions. A buff that is on is in `character.state.buffs`:
 *   {id, name, spell, bonuses, resist, immune, conditionImmune, darkvision, note, left, isMine}
 * `left` is how many rounds it still lasts, or null until the player ends it. `isMine` is one that ends with the character's own concentration.
 * The player's own ones are kept in `character.buffs`, to turn on again.
 */

const to = (targets, amount) => [targets].flat().map(it => ({to: it, ...amount}));
const ATTACKS = ["attack", "spell.attack"];
const ALL_ROLLS = [...ATTACKS, "check", "save"];
const advantage = {mode: "advantage"};
const disadvantage = {mode: "disadvantage"};
const WEAPONS = ["bludgeoning", "piercing", "slashing"];
const ELEMENTS = ["acid", "cold", "fire", "lightning", "thunder"];
const ALL_DAMAGE = [...ELEMENTS, ...WEAPONS, "force", "necrotic", "poison", "psychic", "radiant"];

/** Ready to turn on. `spell` is where the text and the duration come from, if it isn't the name. With `pick`, the player picks one resistance. */
export const BUFFS = [
	{name: "Absorb Elements", pick: ELEMENTS, note: "Your next melee hit deals 1d6 more damage of that type."},
	{name: "Aid", bonuses: to("hp", {value: 5})},
	{name: "Armor of Agathys", temp: 5, note: "While these temporary hit points last, a creature that hits you in melee takes 5 cold damage."},
	{name: "Bane", bonuses: to([...ATTACKS, "save"], {dice: "-1d4"})},
	{name: "Barkskin", bonuses: to("ac.min", {value: 16})},
	{name: "Beacon of Hope", bonuses: to("save.wis", advantage), note: "Advantage on death saves, and healing gives as much as it can."},
	{name: "Blade Ward", resist: WEAPONS, note: "Only against weapon attacks."},
	{name: "Bless", bonuses: to([...ATTACKS, "save"], {dice: "1d4"})},
	{name: "Blur", note: "Attacks against you have disadvantage."},
	{name: "Crusader's Mantle", bonuses: to("damage", {dice: "1d4"}), note: "The extra damage is radiant."},
	{name: "Darkvision", darkvision: 60},
	{name: "Death Ward", note: "The first time you would drop to 0 hit points, you drop to 1 instead, and this ends."},
	{name: "Divine Favor", bonuses: to("damage", {dice: "1d4"}), note: "The extra damage is radiant."},
	{name: "Elemental Weapon", bonuses: [...to("attack", {value: 1}), ...to("damage", {dice: "1d4"})]},
	{name: "Bear's Endurance", spell: "Enhance Ability", bonuses: to("check.con", advantage), temp: "2d6"},
	{name: "Bull's Strength", spell: "Enhance Ability", bonuses: to("check.str", advantage)},
	{name: "Cat's Grace", spell: "Enhance Ability", bonuses: to("check.dex", advantage)},
	{name: "Eagle's Splendor", spell: "Enhance Ability", bonuses: to("check.cha", advantage)},
	{name: "Fox's Cunning", spell: "Enhance Ability", bonuses: to("check.int", advantage)},
	{name: "Owl's Wisdom", spell: "Enhance Ability", bonuses: to("check.wis", advantage)},
	{name: "Enlarge", spell: "Enlarge/Reduce", bonuses: [...to(["check.str", "save.str"], advantage), ...to("damage", {dice: "1d4"})]},
	{name: "Reduce", spell: "Enlarge/Reduce", bonuses: [...to(["check.str", "save.str"], disadvantage), ...to("damage", {dice: "-1d4"})]},
	{name: "Expeditious Retreat", note: "You can Dash as a bonus action."},
	{name: "False Life", temp: "1d4 + 4"},
	{name: "Fly", bonuses: to("speed.fly", {value: 60})},
	{name: "Foresight", bonuses: to(ALL_ROLLS, advantage), note: "Attacks against you have disadvantage."},
	{name: "Freedom of Movement", note: "Difficult terrain and magic can't slow you down."},
	{name: "Gift of Alacrity", bonuses: to("initiative", {dice: "1d8"})},
	{name: "Guidance", bonuses: to("check", {dice: "1d4"}), note: "For one ability check: then turn it off."},
	{name: "Haste", bonuses: [...to("ac", {value: 2}), ...to("speed", {times: 2}), ...to("save.dex", advantage)], note: "One more action each turn, only for one weapon attack, Dash, Disengage, Hide or Use an Object. When it ends, you can't move or act until after your next turn."},
	{name: "Heroes' Feast", bonuses: [...to("hp", {value: 11}), ...to("save.wis", advantage)], immune: ["poison"], conditionImmune: ["frightened"], rounds: 14400},
	{name: "Heroism", conditionImmune: ["frightened"], note: "At the start of each of your turns, you gain temporary hit points: the caster's modifier."},
	{name: "Hex", bonuses: to("damage", {dice: "1d6"}), note: "Only against the target. The extra damage is necrotic."},
	{name: "Hunter's Mark", bonuses: to("damage", {dice: "1d6"}), note: "Only against the target."},
	{name: "Holy Aura", bonuses: to("save", advantage), note: "Attacks against you have disadvantage."},
	{name: "Holy Weapon", bonuses: to("damage", {dice: "2d8"}), note: "The extra damage is radiant."},
	{name: "Invisibility", bonuses: to(ATTACKS, advantage), note: "It ends when you attack or cast a spell. Attacks against you have disadvantage."},
	{name: "Greater Invisibility", bonuses: to(ATTACKS, advantage), note: "Attacks against you have disadvantage."},
	{name: "Longstrider", bonuses: to("speed", {value: 10})},
	{name: "Mage Armor", bonuses: to("ac.base", {value: "13 + dex", when: "no armor"})},
	{name: "Magic Weapon", bonuses: to(["attack", "damage"], {value: 1})},
	{name: "Mirror Image", note: "Three duplicates: an attack against you may hit one of them instead."},
	{name: "Pass without Trace", bonuses: to("skill.stealth", {value: 10})},
	{name: "Protection from Energy", pick: ELEMENTS},
	{name: "Protection from Evil and Good", note: "Aberrations, celestials, elementals, fey, fiends and undead have disadvantage on attacks against you, and can't charm, frighten or possess you."},
	{name: "Protection from Poison", resist: ["poison"], note: "Advantage on saves against being poisoned."},
	{name: "Resistance", bonuses: to("save", {dice: "1d4"}), note: "For one saving throw: then turn it off."},
	{name: "Sanctuary", note: "Who attacks you must first succeed on a Wisdom save. It ends when you attack or harm someone."},
	{name: "Shield", bonuses: to("ac", {value: 5}), note: "No damage from Magic Missile."},
	{name: "Shield of Faith", bonuses: to("ac", {value: 2})},
	{name: "Slow", bonuses: [...to(["ac", "save.dex"], {value: -2}), ...to("speed", {times: 0.5})], note: "No reactions, and an action or a bonus action each turn, not both."},
	{name: "Spider Climb", bonuses: to("speed.climb", {value: "speed"})},
	{name: "Stoneskin", resist: WEAPONS, note: "Only against nonmagical damage."},
	{name: "Tenser's Transformation", temp: 50, bonuses: to("attack", advantage), note: "Weapon hits deal 2d12 more force damage. You can't cast spells."},
	{name: "Warding Bond", bonuses: to(["ac", "save"], {value: 1}), resist: ALL_DAMAGE},
	{name: "Bardic Inspiration", spell: null, bonuses: to([...ATTACKS, "check", "save"], {dice: "1d6"}), rounds: 100, note: "For one roll: then turn it off."},
	{name: "Dodging", spell: null, bonuses: to("save.dex", advantage), rounds: 1, note: "Attacks against you have disadvantage."},
	{name: "Half cover", spell: null, bonuses: to(["ac", "save.dex"], {value: 2})},
	{name: "Three-quarters cover", spell: null, bonuses: to(["ac", "save.dex"], {value: 5})},
].sort((a, b) => a.name.localeCompare(b.name));

/** The buffs that a spell can give, as some have a choice. */
export const buffsOf = spellName => BUFFS.filter(it => (it.spell ?? (it.spell === null ? null : it.name)) === spellName);
export const spellNameOf = ({name, spell}) => spell === null ? null : spell ?? name;

/** What conditions do to the character's own numbers. The rest is in their text. */
const CONDITION_RULES = {
	blinded: to(ATTACKS, disadvantage),
	frightened: to([...ATTACKS, "check"], disadvantage),
	grappled: to("speed", {times: 0}),
	invisible: to(ATTACKS, advantage),
	paralyzed: to("speed", {times: 0}),
	petrified: to("speed", {times: 0}),
	poisoned: to([...ATTACKS, "check"], disadvantage),
	prone: to(ATTACKS, disadvantage),
	restrained: [...to([...ATTACKS, "save.dex"], disadvantage), ...to("speed", {times: 0})],
	stunned: to("speed", {times: 0}),
	unconscious: to("speed", {times: 0}),
};
/** By level of exhaustion; the earlier ones stay. */
const EXHAUSTION = [to("check", disadvantage), to("speed", {times: 0.5}), to([...ATTACKS, "save"], disadvantage), to("hp", {times: 0.5}), to("speed", {times: 0})];

/** Everything that works on the character now, as sources of bonuses. */
export const effectsOn = ({buffs, conditions, exhaustion}) => [
	...buffs.map(it => ({...it, bonuses: it.bonuses ?? []})),
	...conditions.map(it => ({id: `condition/${it}`, name: sentence(it), bonuses: CONDITION_RULES[it] ?? [], ...(it === "petrified" ? {resist: ALL_DAMAGE, immune: ["poison"]} : {})})),
	...exhaustion > 0 ? [{id: "exhaustion", name: "Exhaustion", bonuses: EXHAUSTION.slice(0, exhaustion).flat()}] : [],
];

/* ----- How long ----- */

const ROUNDS = {round: 1, turn: 1, minute: 10, hour: 600, day: 14400};
/** How many rounds a spell lasts, or null if the books don't say. */
export function roundsOf (spell) {
	const [{duration} = {}] = spell?.duration ?? [];
	return duration ? (ROUNDS[duration.type] ?? 0) * (duration.amount ?? 1) || null : null;
}
const count = (value, unit) => `${value} ${unit}${value === 1 ? "" : "s"}`;
/** "10 rounds", "10 minutes", "8 hours" */
export function describeRounds (rounds) {
	if (rounds == null) return "";
	if (rounds <= 10) return count(rounds, "round");
	return rounds < 600 ? count(Math.ceil(rounds / 10), "minute") : count(Math.ceil(rounds / 600), "hour");
}

/** "Dexterity saves", but "armor class" */
const nameInText = target => target.startsWith("save.") ? targetName(target) : targetName(target).replace(/^All /, "").toLowerCase();

/** What a buff does, in a few words: "+2 armor class, ×2 speed" */
export function describeBuff ({bonuses = [], resist, immune, conditionImmune, darkvision, temp, pick}) {
	const byAmount = new Map();
	for (const it of bonuses.filter(it => it.to !== "ac.min")) byAmount.set(describeAmount(it), [...byAmount.get(describeAmount(it)) ?? [], it.to]);
	const names = list => list.length > 5 ? "all damage" : list.join(", ");
	return [
		...[...byAmount].map(([amount, targets]) => `${amount} ${/vantage/.test(amount) ? "on " : ""}${targets.map(nameInText).join(", ")}`),
		...bonuses.filter(it => it.to === "ac.min").map(it => `armor class of at least ${it.value}`),
		temp && `${temp} temporary hit points`,
		pick && "resistance to a damage type",
		resist?.length && `resistance to ${names(resist)}`,
		immune?.length && `immune to ${names(immune)}`,
		conditionImmune?.length && `can't be ${conditionImmune.join(", ")}`,
		darkvision && `darkvision ${darkvision} ft.`,
	].filter(Boolean).map((it, i) => i ? it : sentence(it)).join(" · ");
}

/* ----- On and off ----- */

/** Turn a buff on. The same one doesn't count twice: the new one takes its place. */
export function turnOn (character, buff, {isMine = false} = {}) {
	const {state} = character;
	state.buffs = [...state.buffs.filter(it => it.name !== buff.name), {...structuredClone(buff), id: crypto.randomUUID(), left: buff.left ?? null, isMine}];
	logEvent(character, `${buff.name} starts`);
}

export function turnOff (character, id) {
	const {state} = character;
	const buff = state.buffs.find(it => it.id === id);
	if (!buff) return;
	state.buffs = state.buffs.filter(it => it !== buff);
	if (buff.isMine && state.concentration === spellNameOf(buff)) state.concentration = null;
	logEvent(character, `${buff.name} ends`);
}

/** Stop concentrating, which also ends what the character cast on itself with it. */
export function endConcentration (character) {
	const {state} = character;
	const {concentration} = state;
	if (!concentration) return;
	state.concentration = null;
	state.buffs = state.buffs.filter(it => !it.isMine || spellNameOf(it) !== concentration);
	logEvent(character, `Concentration on ${concentration} ends`);
}

/** Time passes, in rounds. Gives the names of the buffs that ended. */
export function passRounds (character, rounds) {
	const over = character.state.buffs.filter(it => it.left != null && it.left <= rounds);
	for (const it of over) turnOff(character, it.id);
	for (const it of character.state.buffs) if (it.left != null) it.left -= rounds;
	return over.map(it => it.name);
}
