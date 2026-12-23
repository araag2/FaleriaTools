import {abilityRows, addMember, canRide, canWear, changeCreature, creaturesIn, hurt, isSteed, isSummoning, memberName, newCreature, pointsLeft, readCreature, readMounts, removeMember, setMount, summon, typeOf} from "../model/summons.js";
import {areaField, textField} from "./forms.js";
import {bookShort, factsOf, linkToCreature, shortSpell, speedOf, statBlock, subtitleOf, toText, tokenOf} from "../texts.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {DAMAGE, HEAL, drawHitPointBar, pAskAmount} from "./hit-points.js";
import {applyFeature, leaveForm, takeForm} from "../model/play.js";
import {canBecome} from "../model/shape.js";
import {describeRounds, end, roundsOf} from "../model/lasting.js";
import {ride, riddenBy} from "../model/round.js";
import {factList, glyph, portrait, segments, signed} from "../view.js";
import {goBack, pShowLink, showDetails, showNumber} from "../details.js";
import {h, icon, iconButton, logError, menuButton, toast} from "../../tools/shared/dom.js";
import {rollAmount, rollCheck, rollTotal} from "../rolls.js";
import {DAMAGE_TYPES} from "../model/equipment.js";
import {drawGear} from "./equipment.js";
import {drawGroup, shownFeatures} from "./features.js";
import {drawStepper} from "./uses.js";
import {manualFor} from "../books.js";
import {ABILITY_NAMES, sentence} from "../model/rules.js";
import {showBrowser} from "./browse.js";
import {attack, use} from "./use.js";
import {useMark} from "../marks.js";

/** Summoned creatures and mounts: bringing them, and the Summons tab, which is there as long as they are. */

/* ----- Where they come from ----- */

/** A spell or a feature that names creatures: {name, ent, source, level, refs, tests, manual} */
const originOf = (name, entries, book, more = {}) => ({name, ...creaturesIn(entries), manual: manualFor(book), ...more});
const originOfSpell = (ent, source, level) => originOf(ent.name, ent.entries, ent.source, {ent, source, level});

function originsOf (session) {
	const spells = session.sheet.spellcasting.sources.flatMap(source => source.spells.filter(it => isSummoning(it.ent)).map(it => originOfSpell(it.ent, source, it.level)));
	const features = shownFeatures(session).map(it => originOf(it.name, it.entries, it.book ?? "PHB", {isPassive: it.activation === "passive"})).filter(it => it.refs.length);
	return [...spells, ...features];
}

/** What a kind of creature means depends on the book it is in: those of the manual, and of the books that the site shows. */
const isFrom = ({refs, tests, manual, isPassive}, ent, shown) => refs.some(ref => [ent.name, ent._versionBase_name].some(name => name && ref === `${name}|${ent.source}`.toLowerCase()) && (!isPassive || ent.summonedByClass))
	|| (tests.some(test => test(ent)) && (ent.source === manual || shown.has(ent)));

const booksOf = ({refs, tests, manual}) => [...refs.map(it => it.split("|")[1]), ...tests.length ? [manual] : []];

const classFor = ({sheet}, {summonedByClass}) => sheet.classes.find(it => it.ent.name === summonedByClass?.split("|")[0]);
/** As strong as the spell or the class makes it. */
const pScale = (session, ent, origin) => session.books.pScaleCreature(ent, {spellLevel: origin?.level, classLevel: classFor(session, ent)?.level ?? session.sheet.level});

/** The creature with the numbers of who brings it. */
async function pPrepare (session, ent, origin) {
	const {sheet} = session;
	const cls = classFor(session, ent);
	const {sources} = sheet.spellcasting;
	const source = origin?.source ?? sources.find(it => it.id === cls?.id) ?? sources[0];
	const mods = Object.fromEntries(Object.entries(sheet.abilities).map(([id, it]) => [id, it.mod]));
	const scaled = await pScale(session, ent, origin);
	return {
		...readCreature(scaled, {mods, prof: sheet.prof, ...source && {attack: source.attack.value, dc: source.dc.value, mod: mods[source.ability]}}),
		kind: subtitleOf("monster", scaled),
		picture: tokenOf(ent),
		speed: speedOf(scaled),
		facts: factsOf("monster", scaled),
	};
}

/* ----- Bringing them ----- */

const openTab = session => session.look(view => { view.tab = "summons"; });

/** `origin` is the spell it comes from, if that is still at work. */
function bring (session, creature, {count = 1, origin = null, isMount = false} = {}) {
	const spell = origin?.ent;
	session.change(it => summon(it, creature, {count, isMount, ...spell && {spell: spell.name, left: roundsOf(spell), isMine: shortSpell(spell).isConcentration}}));
	toast(`${creature.name}${count > 1 ? ` × ${count}` : ""} ${count > 1 ? "are" : "is"} here.`, ["Undo", () => session.undo()], session.character.view.tab !== "summons" && ["Show", () => openTab(session)]);
}

const TYPES = ["aberration", "beast", "celestial", "construct", "dragon", "elemental", "fey", "fiend", "giant", "humanoid", "monstrosity", "ooze", "plant", "undead"];

const OWN = "Your spells and features";
const USUAL = "Usual mounts";

/** Bring a creature of the books by its name, such as what an infusion makes. */
export async function bringNamed (session, name) {
	const {books} = session;
	try {
		await books.pLoadCreatures();
		const ent = books.creatures({isWithHidden: true}).find(it => it.name === name);
		if (ent) bring(session, await pPrepare(session, ent, null));
	} catch (e) {
		toast("This creature couldn't be loaded.");
		logError(e);
	}
}

/** Turn into a creature, with a feature such as Wild Shape or without one. */
function become (session, creature, feature) {
	const fn = it => {
		if (feature) applyFeature(it, session.sheet, feature);
		takeForm(it, creature, feature?.becomes);
	};
	if (feature) use(session, {unit: feature.activation, name: feature.name, note: creature.name}, fn);
	else session.change(fn);
	toast(`You have the form of ${creature.name} now.`, ["Undo", () => session.undo()], session.character.view.tab !== "summons" && ["Show", () => openTab(session)]);
}
export const showForms = (session, feature) => showSummons(session, {as: "form", feature});

const WAYS = [["creature", "Creature"], ["mount", "Mount"], ["form", "Your own form"]];
const TITLES = {creature: "Summon a creature", mount: "Add a mount", form: "Take a form"};
const BUTTONS = {creature: "Summon", mount: "Add", form: "Become"};

/**
 * Pick a creature. After casting a spell, `cast` is {ent, source, level}, and what the spell can bring comes first.
 * `as` is what it comes as: a "creature", a "mount", or the "form" of the character itself, with the `feature` that does it.
 */
export function showSummons (session, {cast = null, as = cast && isSteed(cast.ent) ? "mount" : "creature", feature = null} = {}) {
	const {books, character} = session;
	const isMount = as === "mount";
	const isForm = as === "form";
	const origin = cast && originOfSpell(cast.ent, cast.source, cast.level);
	// Nothing to pick from: the spell itself says what it is
	if (origin && !origin.refs.length && !origin.tests.length) return bring(session, newCreature(cast.ent), {origin});

	const origins = [origin, ...originsOf(session)].filter(Boolean).filter((it, i, all) => all.findIndex(other => other.name === it.name) === i);
	let shown = new Set(books.creatures());
	let count = 1;
	let isLoading = true;
	const counter = h("span", {});
	const setCount = to => {
		count = to;
		counter.replaceChildren(drawStepper({value: count, key: "summon/count", less: count > 1 ? () => setCount(count - 1) : null, more: () => setCount(count + 1), labels: ["One less", "One more"]}));
	};
	setCount(1);
	const start = (creature, from) => {
		goBack();
		if (isForm) become(session, creature, feature);
		else bring(session, creature, {count, origin: from, isMount: isMount || !!creature.isMount});
	};
	let isUsual = () => false;
	const own = character.creatures.map(it => h("span", {class: "grant"},
		h("button", {type: "button", title: "Bring it back", onclick: () => start(it, origin)}, it.name),
		iconButton("close", `Forget ${it.name}`, evt => {
			evt.currentTarget.parentElement.remove();
			session.change(to => { to.creatures = to.creatures.filter(other => other.id !== it.id); });
		}),
	));

	const refresh = showBrowser({
		title: cast?.ent.name ?? feature?.name ?? TITLES[as],
		kind: "monster",
		label: BUTTONS[as],
		hidden: "Also all others of the Monster Manuals",
		filter: origin?.name ?? feature?.name ?? (isMount ? USUAL : isForm ? "Beast" : origins.length ? OWN : undefined),
		filters: [
			...feature ? [[feature.name, ent => canBecome(feature.becomes, ent)]] : [],
			...isMount ? [[USUAL, ent => isUsual(ent)]] : [],
			...origin || isForm || !origins.length ? [] : [[OWN, ent => origins.some(it => isFrom(it, ent, shown))]],
			...(isForm ? [] : origins).map(it => [it.name, ent => isFrom(it, ent, shown)]),
			...TYPES.map(it => [sentence(it), ent => typeOf(ent) === it]),
		],
		getList: ({isWithHidden, filter}) => books.creatures({isWithHidden: true}).filter(it => isWithHidden || filter === origin?.name || filter === USUAL || shown.has(it) || origins.some(from => isFrom(from, it, shown))),
		isLoading: () => isLoading,
		drawInfo: ent => [colored(h("span", {class: "creature-type"}, symbol("creature", typeOf(ent) ?? "")), "creature", typeOf(ent)), !!ent.cr && h("span", {}, `CR ${ent.cr.cr ?? ent.cr}`), h("span", {class: "book"}, bookShort(ent.source))],
		drawText: ent => {
			const box = h("div");
			pScale(session, ent, origin).then(it => box.append(statBlock(it))).catch(logError);
			return box;
		},
		add: ent => {
			// Without a spell that was just cast, it belongs to the one the character concentrates on, if that can bring it
			const from = origin ?? origins.find(it => it.name === session.character.state.concentration && isFrom(it, ent, shown));
			pPrepare(session, ent, from ?? origins.find(it => isFrom(it, ent, shown))).then(it => start(it, from)).catch(e => {
				toast("This creature couldn't be loaded.");
				logError(e);
			});
		},
		top: h("div", {class: "summon-top"},
			feature ? h("p", {class: "hint"}, describeForm(feature.becomes)) : segments(cast ? WAYS.slice(0, 2) : WAYS, as, to => { goBack(); showSummons(session, {cast, as: to}); }),
			!isForm && h("span", {class: "summon-count"}, "How many", counter),
			!!own.length && !isForm && h("span", {class: "summon-own"}, "Yours", own),
			!isForm && h("button", {type: "button",
				class: "text-button",
				onclick: () => {
					start(newCreature(), null);
					showForm(session, session.character.state.summons.at(-1).id);
				}}, icon("add"), "Make your own"),
		),
	});
	const update = () => { shown = new Set(books.creatures()); isUsual = readMounts(books.isLoaded("item") ? books.list("item", {isWithHidden: true}) : [], books.list("spell", {isWithHidden: true})); refresh(); };
	// What is needed first is quick; all the others follow
	(async () => {
		await books.pLoadCreatures([...new Set((origin ? [origin] : origins).flatMap(booksOf))]);
		if (origin) isLoading = false;
		update();
		await Promise.all([books.pLoadCreatures(), isMount && books.pLoad("item")]);
		isLoading = false;
		update();
	})().catch(e => {
		toast("The creatures couldn't be loaded.");
		logError(e);
	});
}

const FRACTIONS = {0.125: "1/8", 0.25: "1/4", 0.5: "1/2"};
const describeForm = ({rating, canFly, temporary, hours}) => [`Beasts up to challenge rating ${FRACTIONS[rating] ?? rating}${canFly ? "" : " that can't fly"}`, temporary && `${temporary} temporary hit points`, hours && `for ${hours} hour${hours === 1 ? "" : "s"}`].filter(Boolean).join(" · ");

/** After a spell was cast: what to do about its creatures, as a function, or null if it brings none. `isMain` tells whether that is what the spell is for. */
export function summonWith (session, cast) {
	if (!isSummoning(cast.ent)) return null;
	return {isMain: !cast.ent.savingThrow || /^summon/i.test(cast.ent.name), open: () => showSummons(session, {cast})};
}

/* ----- Changing one ----- */

const DAMAGES = [[null, "No type"], ...Object.values(DAMAGE_TYPES).sort().map(it => [it, sentence(it)])];

function showForm (session, id) {
	const find = () => session.character.state.summons.find(it => it.id === id);
	const set = fn => (character, val) => changeCreature(character, id, it => fn(it, val));
	const put = (key, {isNumber = false} = {}) => set((it, val) => { if (!isNumber || val != null) it[key] = val; });
	const change = fn => session.change(character => changeCreature(character, id, fn));
	const drawRow = ({id: partId, name, hit, damage: [{dice, type} = {}] = []}) => {
		const putIn = fn => (character, val) => changeCreature(character, id, it => fn(it.parts.find(part => part.id === partId), val));
		const field = (key, value, props) => h("input", {"type": "text", value, "data-key": `summon/${partId}/${key}`, ...props});
		const setDamage = more => it => { it.damage = [{dice: "0", type: null, ...it.damage?.[0], ...more}, ...(it.damage ?? []).slice(1)].filter(own => own.dice); };
		return h("div", {class: "part-row"},
			field("name", name, {ariaLabel: "Name", placeholder: "Name", oninput: evt => session.change(it => putIn((part, val) => { part.name = val; })(it, evt.target.value), {key: `summon/${partId}/name`})}),
			field("hit", hit == null ? "" : signed(hit), {ariaLabel: "To hit", placeholder: "To hit", onchange: evt => session.change(it => putIn(part => { const val = Number.parseInt(evt.target.value.replace("−", "-")); if (Number.isNaN(val)) delete part.hit; else part.hit = val; })(it))}),
			field("dice", dice ?? "", {ariaLabel: "Damage", placeholder: "1d6 + 2", onchange: evt => session.change(it => putIn(setDamage({dice: evt.target.value.trim()}))(it))}),
			h("select", {"ariaLabel": "Damage type", "data-key": `summon/${partId}/type`, "onchange": evt => session.change(it => putIn(setDamage({type: DAMAGES[evt.target.selectedIndex][0]}))(it))}, DAMAGES.map(([to, label]) => h("option", {selected: to === (type ?? null)}, label))),
			iconButton("remove", "Remove", () => change(it => { it.parts = it.parts.filter(part => part.id !== partId); })),
		);
	};
	showDetails({
		title: () => find()?.name || "Your creature",
		draw: () => {
			const it = find();
			return it && h("div", {class: "fields"},
				textField(session, "summon/name", "Name", it.name, put("name")),
				textField(session, "summon/speed", "Speed", it.speed, put("speed")),
				textField(session, "summon/hp", "Hit points", it.hp, put("hp", {isNumber: true}), {number: true}),
				textField(session, "summon/ac", "Armor class", it.ac, put("ac", {isNumber: true}), {number: true}),
				areaField(session, "summon/note", "Your notes", it.note, put("note"), {rows: 3}),
				h("div", {class: "field is-wide"},
					h("span", {class: "label"}, "What it can do"),
					it.parts.filter(part => part.unit !== "passive").map(drawRow),
					h("button", {type: "button", class: "text-button", onclick: () => change(own => { own.parts.push({id: crypto.randomUUID(), name: "Attack", unit: "action", entries: [], hit: 0, damage: [{dice: "1d6", type: "slashing"}]}); })}, icon("add"), "Add an attack"),
				),
				h("p", {class: "hint is-wide"}, "Your changes are kept for the next time you summon it: it is then under \"Yours\"."),
			);
		},
	});
}

/* ----- Rolling for one ----- */

const total = value => ({value, plusDice: "", mode: null});
const isRollOff = ({character}) => !!character.view.isRollOff;

/** A number that rolls, or only the number if the player doesn't roll in the app. */
const rollButton = (session, label, value, roll) => isRollOff(session)
	? h("b", {class: "roll-button"}, signed(value))
	: h("button", {"type": "button", "class": "roll-button", "title": `Roll ${label}`, "data-key": `roll/${label}`, "onclick": roll}, signed(value));

const labelOf = (creature, part) => `${creature.name}: ${part.name}`;

/** The first damage, with what comes on top of it as the next thing to roll. */
function rollDamage (session, creature, part, {isCritical = false, at = 0} = {}) {
	const {dice, type} = part.damage[at];
	const next = part.damage[at + 1];
	rollAmount(session, labelOf(creature, part), dice, {type, isCritical, actions: next ? [[`+ ${next.dice} ${next.type ?? ""}`, () => rollDamage(session, creature, part, {isCritical, at: at + 1})]] : []});
}

/** Do something with it: that goes to the log, and what can be rolled is. */
function act (session, creature, part) {
	if (creature.isForm && part.hit != null) return attack(session, part.id);
	use(session, {unit: "summon", name: labelOf(creature, part)});
	if (isRollOff(session)) return;
	if (part.hit != null) rollTotal(session, labelOf(creature, part), total(part.hit), {session: null, next: part.damage && {label: "Damage", fn: isCritical => rollDamage(session, creature, part, {isCritical})}});
	else if (part.damage) rollDamage(session, creature, part);
}

const drawSave = ({save: {ability, dc}}) => colored(h("span", {class: "save-chip", title: `The target makes a ${ABILITY_NAMES[ability]} save against ${dc}`}, ability.toUpperCase(), h("b", {}, dc)), "ability", ABILITY_NAMES[ability]);

function drawDamage (session, creature, part) {
	return part.damage.map(({dice, type}, at) => {
		const sign = type && symbol("damage", type);
		const el = isRollOff(session) ? h("b", {class: "roll-button is-dice"}, dice, sign) : h("button", {"type": "button", "class": "roll-button is-dice", "title": `Roll the damage of ${part.name}`, "data-key": `dice/${part.id}/${at}`, "onclick": () => rollDamage(session, creature, part, {at})}, dice, sign);
		return type ? colored(el, "damage", type) : el;
	});
}

/* ----- Riding ----- */

/** The mounts that can be ridden now. */
export const mountsOf = ({character}) => character.state.summons.filter(canRide);
/** Get on a mount, or off with null. */
export function rideOn (session, mount) {
	const before = riddenBy(session.character);
	session.change(it => ride(it, session.sheet, mount?.id ?? null));
	const cost = session.character.state.combat ? " That takes half of your own movement." : "";
	toast(`${mount ? `You ride ${mount.name}: its speed counts now.` : `You are off ${before.name}.`}${cost}`, ["Undo", () => session.undo()]);
}
function rideButton (session, creature) {
	const isRidden = riddenBy(session.character) === creature;
	return h("button", {"type": "button", "class": "wear ride", "ariaPressed": `${isRidden}`, "title": isRidden ? "Get off" : "Its speed then counts as yours", "disabled": !isRidden && !canRide(creature), "data-key": `ride/${creature.id}`, "onclick": () => rideOn(session, isRidden ? null : creature)}, glyph("horse"), isRidden ? "Riding" : "Ride");
}

/* ----- The tab ----- */

function dismiss (session, {id, name}) {
	const hadItems = session.character.items?.some(it => it.wearer === id);
	session.change(it => end(it, id));
	toast(`${name} is gone.${hadItems ? " What it had is in your inventory." : ""}`, ["Undo", () => session.undo()]);
}

/** One of the creatures: its name if there are several, and its hit points. */
function drawMember (session, creature, member) {
	const {id, hp, members} = creature;
	const left = pointsLeft(creature, member);
	const name = memberName(creature, member);
	const change = amount => session.change(it => hurt(it, id, member.id, amount));
	const pAsk = async () => {
		const [how, amount] = await pAskAmount(name, [DAMAGE, HEAL]) ?? [];
		if (how) change(how === "heal" ? -Math.abs(amount) : Math.abs(amount));
	};
	return h("div", {class: `member ${left ? "" : "is-down"}`},
		iconButton("less", "1 damage", () => change(1), {"disabled": !left, "data-key": `${member.id}/less`}),
		h("button", {type: "button", class: "member-main", title: "Damage and healing", onclick: pAsk},
			h("span", {class: "hp-label"}, glyph("heart"), members.length > 1 ? name : "Hit points"),
			h("span", {class: "hp-value"}, h("b", {}, left), h("span", {}, ` / ${hp}`), !left && h("em", {}, "Down")),
			drawHitPointBar(left, hp),
		),
		iconButton("add", "Heal 1", () => change(-1), {"disabled": left === hp, "data-key": `${member.id}/more`}),
		members.length > 1 && iconButton("close", `${name} is gone`, () => session.change(it => removeMember(it, id, member.id))),
	);
}

function drawAbilities (session, creature) {
	const roll = (label, value) => rollButton(session, `${creature.name}: ${label}`, value, () => rollCheck(`${creature.name}: ${label}`, value));
	const bonus = session.sheet.gear[creature.id].save;
	return h("div", {class: "summon-abilities"}, abilityRows(creature).map(({save: own, ...it}) => ({...it, save: own + bonus})).map(({id, name, check, save}) => colored(h("div", {class: "ability"},
		h("span", {class: "ability-name", title: name}, id.toUpperCase()),
		roll(name, check),
		h("div", {class: `ability-save ${save === check ? "" : "is-proficient"}`}, h("span", {}, "Save"), roll(`${name} save`, save)),
	), "ability", name)));
}

function drawPart (session, creature, part) {
	const open = session.ui.openParts ??= new Set();
	const el = h("div", {class: "feature"});
	const text = () => h("div", {class: "feature-text"}, toText(part.entries));
	const button = h("button", {"type": "button",
		"class": "line-main",
		"ariaExpanded": `${open.has(part.id)}`,
		"data-key": `part/${part.id}`,
		"disabled": !part.entries.length,
		"onclick": () => {
			const shown = el.querySelector(".feature-text");
			if (shown) shown.remove();
			else el.append(text());
			open[shown ? "delete" : "add"](part.id);
			button.ariaExpanded = `${!shown}`;
		}}, !!part.entries.length && icon("open"), h("span", {class: "line-name"}, part.name));
	el.append(h("div", {class: "line"},
		button,
		!!part.save && drawSave(part),
		part.hit != null && rollButton(session, labelOf(creature, part), part.hit, () => act(session, creature, part)),
		!!part.damage && drawDamage(session, creature, part),
	));
	if (open.has(part.id)) el.append(text());
	return el;
}

function drawCreature (session, creature) {
	const {id, name, ref, type, kind, picture, speed, spell, left, isMine, isMount, isForm, note, members, skills, facts} = creature;
	const gear = session.sheet.gear[id];
	const {ac, speed: walking} = isForm ? {ac: session.sheet.ac, speed: session.sheet.speeds.walk} : gear;
	const parts = [...gear.attacks, ...creature.parts];
	const number = (title, get) => showNumber(session, `${name}: ${title}`, sheet => isForm ? get({ac: sheet.ac, speed: sheet.speeds.walk}) : get(sheet.gear[id] ?? {}), {isPlain: true});
	const isTied = isMine && session.character.state.concentration === spell;
	const units = [...new Set(parts.map(it => it.unit))];
	const badge = h("span", {class: "summon-token"}, picture ? portrait(picture, name) : symbol("creature", type ?? "") ?? glyph("sparkles"));
	// Without the picture, for example offline, its letters are there
	badge.querySelector("img")?.addEventListener("error", () => badge.replaceChildren(portrait(null, name)));
	return colored(h("section", {class: "card summon"},
		h("header", {class: "summon-head"},
			badge,
			h("div", {},
				h("h2", {}, name, members.length > 1 && h("small", {}, ` × ${members.length}`)),
				(isMount || isForm || !!kind) && h("p", {class: "hint"}, isMount && h("b", {class: "mount-mark"}, glyph("horse-saddle"), "Mount"), isForm && h("b", {class: "mount-mark"}, glyph("paw"), "Your form"), kind),
				(isTied || !!spell || left != null) && h("p", {class: "use-marks"}, isTied && useMark("concentration", {isShort: true}), h("small", {}, [spell, left != null && describeRounds(left)].filter(Boolean).join(" · "))),
			),
			menuButton(icon("more"), () => isForm ? [
				!!ref && ["Read the whole stat block", () => pShowLink(linkToCreature(ref))],
				["Leave the form", () => session.change(leaveForm)],
			] : [
				["Edit", () => showForm(session, id)],
				!isMount && ["One more of them", () => session.change(it => addMember(it, id))],
				canWear(creature) && [isMount ? "No longer a mount" : "Use as a mount", () => session.change(it => setMount(it, id, !isMount))],
				!!ref && ["Read the whole stat block", () => pShowLink(linkToCreature(ref))],
				null,
				["Dismiss", () => dismiss(session, creature), {isDanger: true}],
			], {class: "icon-button", title: "More", ariaLabel: `More for ${name}`}),
		),
		isForm ? h("p", {class: "hint"}, "Your hit points, mental abilities and features stay your own. What you wear does nothing until you leave the form.") : h("div", {class: "members"}, members.map(it => drawMember(session, creature, it))),
		h("div", {class: "summon-numbers"},
			h("button", {type: "button", title: "Where it comes from", onclick: () => number("armor class", it => it.ac)}, glyph("shield-halved"), "Armor class ", h("b", {}, ac.value)),
			h("button", {type: "button", title: "Where it comes from", onclick: () => number("speed", it => it.speed)}, glyph("person-running"), `${speed}`.replace(/\d+/, walking.value)),
			isMount && rideButton(session, creature),
		),
		!isForm && drawAbilities(session, creature),
		(canWear(creature) || !!Object.keys(gear.slots).length) && drawGroup(session, `gear/${id}`, "Equipment", Object.values(gear.slots).flat().length || "", () => drawGear(session, creature), {isOpen: isMount || !!Object.keys(gear.slots).length}),
		units.map(unit => h("div", {class: "part"}, h("h3", {}, useMark(unit)), parts.filter(it => it.unit === unit).map(it => drawPart(session, creature, it)))),
		!isForm && !!Object.keys(skills).length && h("div", {class: "summon-skills"}, Object.entries(skills).map(([skill, value]) => h("span", {}, sentence(skill), rollButton(session, `${name}: ${sentence(skill)}`, value, () => rollCheck(`${name}: ${sentence(skill)}`, value))))),
		!!facts?.length && factList(facts),
		!!note && h("p", {class: "own-note"}, note),
	), "creature", type);
}

export const drawSummons = session => session.character.state.summons.map(it => drawCreature(session, it));

/** What they can do in a round, for the Round tab. */
export const summonActs = ({character, sheet}) => character.state.summons.filter(it => !it.isForm).flatMap(creature => [...sheet.gear[creature.id].attacks, ...creature.parts].filter(it => it.hit != null || it.damage).map(part => ({creature, part, open: () => showDetails({title: labelOf(creature, part), content: toText(part.entries)}), fn: session => act(session, creature, part)})));
