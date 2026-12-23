import {HERO_DIE, applyDeathSave, gainTemporary, heal, hitPointsOf, setDeathSaves, leaveForm, setExhaustion, setHeroDice, spendHeroDie, takeDamage, toggleCondition} from "../model/play.js";
import {buffChips, setMaximum, showBuffs} from "./buffs.js";
import {checkButton, rollAmount, rollCheck, rollTotal} from "../rolls.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {glyph, portrait, signed} from "../view.js";
import {h, icon, iconButton, menuButton, toast} from "../../tools/shared/dom.js";
import {DAMAGE, HEAL, drawHitPointBar, pAskAmount} from "./hit-points.js";
import {pShowLink, showEntry, showNumber} from "../details.js";
import {MAX_LEVEL} from "../model/levels.js";
import {drawPips} from "./uses.js";
import {endConcentration} from "../model/lasting.js";
import {restButtons} from "./rests.js";
import {sentence} from "../model/rules.js";
import {WAYS} from "./round.js";
import {riddenBy, speedsNow, wayToMove} from "../model/round.js";
import {showSummons} from "./summons.js";

/** The top of the sheet: who it is, hit points, the main numbers, and the state the character is in. */

export function drawHead (session, {go, id}) {
	const {character, sheet} = session;
	const left = sheet.choices.filter(it => it.missing).length;
	const tile = (sign, label, get, {key, isPlain = false}) => h("div", {class: "tile"},
		h("button", {type: "button", class: "tile-label", title: "Where it comes from", onclick: () => showNumber(session, label, get, {isPlain, key})}, glyph(sign), label),
		isPlain ? h("b", {}, get(sheet).value) : checkButton(session, label, get, {key}),
	);
	/** Of the character, or of the mount it rides: how it moves now. */
	const drawSpeed = () => {
		const mount = riddenBy(character);
		const way = wayToMove(character, speedsNow(character, sheet));
		const label = mount ? "Riding" : way === "walk" ? "Speed" : WAYS[way][0];
		return tile(mount ? "horse" : "person-running", label, it => speedsNow(session.character, it)[way], {isPlain: true, key: mount || way !== "walk" ? null : "speed"});
	};
	return [
		h("div", {class: "who"},
			portrait(character.details.picture, character.name),
			h("div", {},
				h("h1", {}, character.name || "Unnamed character"),
				h("p", {}, sheet.title),
				h("p", {class: "hint"}, [sheet.race?.name, sheet.background?.name].filter(Boolean).join(" · ")),
				h("div", {class: "who-links"},
					sheet.level < MAX_LEVEL && h("button", {"type": "button", "class": "text-button", "data-key": "level-up", "onclick": () => { session.ui.levelUp = null; go(id, "level"); }}, glyph("arrow-up"), "Level up"),
					!!left && h("button", {type: "button", class: "text-button", onclick: () => go(id, "create")}, `${left} left to choose`, icon("open")),
				),
			),
		),
		hitPointsOf(character, sheet) || !sheet.hp.value ? drawHitPoints(session) : h("div", {class: "dying"}, drawHitPoints(session), drawDeathSaves(session)),
		h("div", {class: "tiles"},
			tile("shield-halved", "Armor class", it => it.ac, {isPlain: true, key: "ac"}),
			tile("bolt", "Initiative", it => it.initiative, {key: "initiative"}),
			drawSpeed(),
			h("div", {class: "tile"}, h("span", {class: "tile-label"}, glyph("star"), "Proficiency"), h("b", {}, signed(sheet.prof))),
		),
		drawState(session),
	];
}

/* ----- Hit points ----- */

function drawHitPoints (session) {
	const {character, sheet} = session;
	const {temp} = character.state;
	const max = Math.max(0, sheet.hp.value);
	const now = hitPointsOf(character, sheet);
	return h("div", {class: "hp"},
		iconButton("less", "1 damage", () => damage(session, 1), {"disabled": !now && !temp, "data-key": "hp-less"}),
		h("button", {type: "button", class: "hp-main", title: "Damage, healing and temporary hit points", onclick: () => pChangeHitPoints(session)},
			h("span", {class: "hp-label"}, glyph("heart"), "Hit points"),
			h("span", {class: "hp-value"}, h("b", {}, now), h("span", {}, ` / ${max}`), !!temp && h("em", {}, `+${temp} temporary`)),
			drawHitPointBar(now, max),
		),
		iconButton("add", "Heal 1", () => session.change(it => heal(it, sheet, 1)), {"disabled": now === max, "data-key": "hp-more"}),
	);
}

/** Damage can end concentration: that takes a Constitution save, which the player rolls. */
function damage (session, amount) {
	const {concentration} = session.character.state;
	session.change(it => takeDamage(it, session.sheet, amount));
	if (!concentration) return;
	if (!session.character.state.concentration) return toast(`Concentration on ${concentration} ends.`);
	toast(`Concentrating on ${concentration}: Constitution save, DC ${Math.max(10, Math.floor(amount / 2))}.`, ["Roll", () => rollTotal(session, "Concentration", session.sheet.concentration)]);
}

/** Four things can happen to hit points. */
export async function pChangeHitPoints (session) {
	const {hp} = session.sheet;
	const showMaximum = h("button", {type: "button", class: "text-button", onclick: () => showNumber(session, "Hit point maximum", it => it.hp, {isPlain: true, key: "hp"})}, `The maximum is ${hp.value}`);
	const [how, amount] = await pAskAmount("Hit points", [DAMAGE, HEAL, ["temporary", [glyph("shield"), "Temporary"]], ["maximum", [glyph("heart-circle-plus"), "Add to maximum"]]], showMaximum) ?? [];
	if (!how) return;
	if (how === "damage") damage(session, Math.abs(amount));
	else session.change(it => how === "heal" ? heal(it, session.sheet, Math.abs(amount)) : how === "maximum" ? setMaximum(it, amount) : gainTemporary(it, Math.abs(amount)));
}

function drawDeathSaves (session) {
	const {passed, failed} = session.character.state.deathSaves;
	const row = (kind, label, count) => h("span", {class: `death-saves is-${kind}`}, label, drawPips(3, 3 - count, left => session.change(it => setDeathSaves(it, kind, 3 - left)), label));
	const roll = () => {
		const {damage, deathSaves} = session.character.state;
		let how = "change";
		rollCheck("Death save", 0, {session,
			onTotal: (total, value) => {
			// With advantage or a hero die, it counts again from how it was before
				session[how](it => { Object.assign(it.state, {damage, deathSaves}); applyDeathSave(it, session.sheet, value, total); });
				how = "amend";
			}});
	};
	return h("div", {class: "dying-saves"},
		row("passed", passed >= 3 ? "Stable" : "Passed", passed),
		row("failed", failed >= 3 ? "Dead" : "Failed", failed),
		passed < 3 && failed < 3 && h("button", {type: "button", class: "button", onclick: roll}, "Roll a death save"),
	);
}

/* ----- Rests, conditions and the like ----- */

const CONDITIONS = ["blinded", "charmed", "deafened", "frightened", "grappled", "incapacitated", "invisible", "paralyzed", "petrified", "poisoned", "prone", "restrained", "stunned", "unconscious"];
const showCondition = name => pShowLink({page: "conditionsdiseases.html", source: "PHB", hash: `${name}_phb`});

/** Something the character is under, which can be read and taken away. */
const stateChip = (kind, name, label, onRead, ...more) => {
	const el = h("span", {class: "state-chip"}, h("button", {type: "button", title: "Read about it", onclick: onRead}, symbol(kind, name), label), more);
	return colored(el, kind, name);
};

/** Dice from the DM, to add to a d20 roll: the box with the result offers it, and they can also be spent here. */
function drawHeroDice (session) {
	const {character: {state: {heroDice}, view}} = session;
	const set = count => () => session.change(it => setHeroDice(it, count));
	const spend = () => {
		session.change(spendHeroDie);
		if (!view.isRollOff) rollAmount(session, "Hero die", HERO_DIE);
	};
	return h("span", {class: `state-chip is-hero ${heroDice > 0 ? "" : "is-none"}`},
		h("button", {"type": "button", "title": "Roll one, a d6. After a d20 roll, the result also offers to add one", "disabled": !(heroDice > 0), "data-key": "hero", "onclick": spend}, glyph("dice-d6"), "Hero dice", h("b", {}, heroDice)),
		iconButton("less", "One hero die less", set(heroDice - 1), {"disabled": !(heroDice > 0), "data-key": "hero/less"}),
		iconButton("add", "One hero die more", set(heroDice + 1), {"data-key": "hero/more"}),
	);
}

function drawState (session) {
	const {character: {state}, books} = session;
	const change = fn => () => session.change(it => fn(it.state, it));
	const spell = state.concentration && books.list("spell").find(it => it.name === state.concentration);
	return h("div", {class: "state"},
		h("div", {class: "buttons rests"}, restButtons(session)),
		h("div", {class: "state-chips"},
			h("button", {"type": "button", "class": "state-toggle", "ariaPressed": `${state.inspiration}`, "data-key": "inspiration", "onclick": change(it => { it.inspiration = !it.inspiration; })}, glyph("sparkles"), "Inspiration"),
			drawHeroDice(session),
			state.concentration && h("span", {class: "state-chip is-concentration"},
				h("button", {type: "button", title: "Read about it", onclick: () => spell && showEntry("spell", spell)}, glyph("brain-circuit"), `Concentrating on ${state.concentration}`),
				iconButton("close", "Stop concentrating", change((_, it) => endConcentration(it))),
			),
			!!session.sheet.form && h("span", {class: "state-chip is-form"},
				h("button", {type: "button", title: "What it can do", onclick: () => session.look(view => { view.tab = "summons"; })}, glyph("paw"), `In the form of ${session.sheet.form.name}`),
				iconButton("close", "Leave the form", change((_, it) => leaveForm(it))),
			),
			buffChips(session),
			state.exhaustion > 0 && stateChip("condition", "exhaustion", `Exhaustion ${state.exhaustion}`, () => showCondition("exhaustion"),
				iconButton("less", "One level less", change((_, it) => setExhaustion(it, state.exhaustion - 1)), {"data-key": "exhaustion/less"}),
				iconButton("add", "One level more", change((_, it) => setExhaustion(it, state.exhaustion + 1)), {"data-key": "exhaustion/more"}),
			),
			state.conditions.map(name => stateChip("condition", name, sentence(name), () => showCondition(name), iconButton("close", `No longer ${name}`, change((_, it) => toggleCondition(it, name))))),
			menuButton([icon("add"), "Condition"], () => [
				...CONDITIONS.map(name => [[symbol("condition", name), sentence(name)], change((_, it) => toggleCondition(it, name)), {isCurrent: state.conditions.includes(name)}]),
				[[symbol("condition", "exhaustion"), "Exhaustion"], change((_, it) => setExhaustion(it, state.exhaustion + 1)), {isCurrent: state.exhaustion > 0}],
			], {class: "text-button"}),
			h("button", {"type": "button", "class": "text-button", "title": "Haste, Bless, Shield of Faith, temporary hit points and more", "data-key": "add-buff", "onclick": () => showBuffs(session)}, icon("add"), "Buff"),
			h("button", {"type": "button", "class": "text-button", "title": "A creature that fights or works for you, or a mount", "data-key": "add-summon", "onclick": () => showSummons(session)}, icon("add"), "Summon"),
		),
	);
}
