import {classesOf, refOf, subclassRef} from "./character.js";
import {matchesWeapon} from "./equipment.js";
import {featureRules, rulesAt} from "./feature-rules.js";
import {ABILITIES, ABILITY_NAMES, DEFENSES, SENSES, SKILLS, TOOLS, atLevel, firstLevel, sentence} from "./rules.js";
import {TOOL_CATEGORIES, TOOL_CHOICES, anyToolKey, isToolFor} from "./item-kinds.js";

/**
 * Reads what a character is made of: the features it has, what those give, and every choice there is to make.
 *
 * A choice: {id, step, from, at, label, kind, count, options, picked, isOptional, allowsOther}
 *  id       where its picks are stored in the character. It must stay the same when the character levels up
 *  step     the step of the creator that shows it: start, race, class, background, spells, equipment
 *  at       the level of the class that it comes with
 *  options  a function, as some are long: [{value, label, note, ent, isUnmet}]. A value of an entry is its ref ("Alert|PHB")
 *  kind     how to show it: "feat" and "spell" have long lists, "asi" is a stat increase or a feat, "way" is one or the other
 *  usual    what counts until something is picked
 */

/** Where something is from that the player added. */
const ADDED = "Added by you";

const lower = txt => `${txt}`.toLowerCase();
const isRef = val => val.includes("|");

/** The keys with which races, backgrounds, feats and rules give proficiencies, and what they are for. */
const PROFICIENCIES = {skillProficiencies: "skill", toolProficiencies: "tool", languageProficiencies: "language", armorProficiencies: "armor", weaponProficiencies: "weapon", savingThrowProficiencies: "save"};
const KIND_LABELS = {skill: "Skills", tool: "Tools", language: "Languages", armor: "Armor", weapon: "Weapons", save: "Saving throws", expertise: "Expertise", pick: "Your choice"};
const ANY_LABELS = {anyArtisansTool: "Artisan's tools", anyGamingSet: "Gaming set", anyMusicalInstrument: "Musical instrument", anyProficientSkill: "Expertise", anyProficientTool: "Expertise", ...Object.fromEntries(TOOL_CATEGORIES.map(([id, label]) => [anyToolKey(id), `${label} tool`]))};
/** What a name such as "light" is in full, where different kinds are together. */
const FULL_LABELS = {armor: name => name === "shield" ? "Shields" : `${sentence(name)} armor`, weapon: name => ["simple", "martial"].includes(name) ? `${sentence(name)} weapons` : sentence(name)};

/** The rules of a feature that the rest of the app reads from it (see feature-rules.js). */
const KEPT_RULES = ["bonuses", "uses", "weapons", "unarmed", "isSwitch", "lasts", "group", "isOffHandFull", "pool", "roll", "attacks", "bonusAttack", "marks", "infusion", "infuses", "infusesMore", "gives", "recover", "freeCast", "asBonus", "masters", "form", "formMore", "isReliable", "asks", "again", "atInitiative", "extendsDarkvision", "swapsFreely"];
/** "Brutal Critical (2 dice)" is "Brutal Critical", only better. */
const baseName = name => name.replace(/\s*\([^)]*\)$/, "");
/** An optional feature as it is stored, and the name of the feature that it takes the place of, if its text says so. */
const optionalValue = ({name, level}) => `${name}|${level}`;
const replacedBy = ({entries}) => /replaces the ([^|{}"]+?) feature/.exec(JSON.stringify(entries))?.[1];

/** Parts of a race that only describe it, so they don't need a card of their own. */
const RACE_BASICS = /^(age|alignment|size|speed|size and speed|creature type|languages?|mortal subtype|.*ability score.*)$/i;

export class Reader {
	features = [];
	elements = {};
	choices = [];
	/** [{kind, name, from}]: proficiencies, defenses and senses. `kind` is as in PROFICIENCIES, or "expertise", "resist", ..., "darkvision" */
	grants = [];
	/** Ability score increases: [{ability, value, max, from}] */
	increases = [];
	/** Spells that come with something: [{ref, mode, use, ability, from, id}] */
	spells = [];
	/** Spells that are added to the list of a class: [{id, refs, filter}] */
	extraSpells = [];
	speeds = {};
	/** Kinds of weapons that count for a feature, by the mark they get: {kensei: ["longsword"]} */
	weaponKinds = {};
	/** What the mortal type allows instead of the usual stat bonus: [{con: 3}] */
	statBonuses = [];
	/** [{ref, ent, level, isFirst, subclass, id}] */
	classes = [];
	/** Refs that aren't in the books (any more): [{kind, ref}] */
	missing = [];

	constructor (character, books) {
		this.character = character;
		this.books = books;
		this.level = character.levels.length;
		this.#readAspiration();
		this.#readRace();
		this.#readBackground();
		for (const [i, {ref, level}] of classesOf(character).entries()) this.#readClass(ref, level, i === 0);
		for (const {kind, name} of character.grants) this.grants.push({kind, name, from: ADDED, isOwn: true});
		for (const {ref, to} of character.spells) this.spells.push({ref, mode: "added", use: null, ability: null, from: ADDED, id: this.classes.some(it => it.id === to) ? to : "added"});
	}

	/* ----- Choices ----- */

	/** Ask for something, and give what is picked so far. Picks beyond the count stay stored: they return with the level they came with. With `canExceed`, they all count.
	 * `source` is where it comes from, {step, label, at}. */
	choose ({id, count = 1, usual = null, ...choice}, {step, label: from, at = 1} = {}) {
		const all = this.character.picks[id] ?? (usual ? [usual] : []);
		const picked = choice.canExceed ? all : all.slice(0, count);
		const missing = choice.isOptional ? 0 : Math.max(0, count - picked.length);
		this.choices.push({step, from, at, count, missing, ...choice, id, picked});
		return picked;
	}

	#find (kind, ref) {
		const ent = this.books.get(kind, ref);
		if (!ent && ref) this.missing.push({kind, ref});
		return ent;
	}

	/* ----- Where features come from ----- */

	/** Its proficiencies and features only count at level 0. After that, the character has what the Aspiration leaves behind. */
	#readAspiration () {
		const ent = this.#find("aspiration", this.character.aspiration);
		const {aspiration: data, ...rules} = getOwnRules(ent) ?? {};
		if (!data) return;
		const source = {id: "aspiration", step: "start", label: ent.name, level: this.level};
		this.aspiration = {ent, ...data};
		const isLevelZero = this.level === 0;
		for (const [i, feature] of (data[isLevelZero ? "features" : "keeps"] ?? []).entries()) this.#addFeature(feature, source, {kind: "aspiration", rules: isLevelZero && i === 0 ? rules : null});
		if (isLevelZero) {
			this.#readGrants({...data, feats: null}, source); // its feats are for later
			if (!data.features?.length) this.#addBonuses(rules, source);
		} else if (data.feats?.length) this.#chooseFeat({id: "aspiration/feat", label: data.keeps?.[0]?.name ?? "Feat", options: data.feats}, source);
	}

	#readRace () {
		const ent = this.#find("race", this.character.race);
		if (!ent) return;
		this.race = ent;
		const source = {id: "race", step: "race", label: ent.name, level: this.level};
		const speeds = typeof ent.speed === "number" ? {walk: ent.speed} : ent.speed ?? {walk: 30};
		for (const [kind, feet] of Object.entries(speeds)) if (kind !== "choose") this.speeds[kind] = feet === true ? speeds.walk : feet;
		if (ent.size?.length > 1) this.choose({id: "race/size", label: "Size", options: () => ent.size.map(it => ({value: it, label: {T: "Tiny", S: "Small", M: "Medium", L: "Large"}[it] ?? it}))}, source);
		// Its ability score bonuses are left out on purpose: in Faleria, they are the same for everyone
		this.#readGrants(ent, source);
		// A subrace is a race of its own here, with what it and its race do
		const base = ent._baseName ? this.books.get("race", `${ent._baseName}|${ent._baseSource}`) : null;
		const [own, inherited] = [getOwnRules(ent), getOwnRules(base)];
		const isSame = JSON.stringify(own) === JSON.stringify(inherited);
		for (const [i, rules] of (!base || isSame ? [own] : [inherited, own]).entries()) {
			const from = {...source, id: i ? "race/sub" : "race"};
			this.#readGrants(rules, from);
			this.#addBonuses(rules, from);
			this.statBonuses.push(...rules?.statBonuses ?? []);
		}
		// What it does was read above, for the mortal type as a whole
		for (const entry of ent.entries ?? []) if (entry.name && !RACE_BASICS.test(entry.name)) this.#addFeature(entry, source, {kind: "race", ent, rules: null});
	}

	#readBackground () {
		const ent = this.#find("background", this.character.background);
		if (!ent) return;
		this.background = ent;
		const source = {id: "background", step: "background", label: ent.name, level: this.level};
		// The 2024 backgrounds come with stats and an origin feat, which Faleria doesn't use
		this.#readGrants(ent.ability ? {...ent, feats: null} : ent, source);
		this.#readGrants(getOwnRules(ent), source);
		for (const entry of ent.entries ?? []) {
			if (entry.name && /^feature:/i.test(entry.name)) this.#addFeature({...entry, name: entry.name.replace(/^feature:\s*/i, "")}, source, {kind: "background", ent, rules: null});
		}
	}

	#readClass (ref, level, isFirst) {
		const ent = this.#find("class", ref);
		if (!ent) return;
		const source = {id: `class/${ref}`, step: "class", label: ent.name, level};
		const cls = {ref, ent, level, isFirst, id: source.id, subclass: null};
		this.classes.push(cls);

		this.#readClassProficiencies(isFirst ? ent.startingProficiencies : ent.multiclassing?.proficienciesGained, source);
		if (isFirst) {
			for (const ability of ent.proficiency ?? []) this.#grant("save", ability, ent.name);
			this.#readGrants(getOwnRules(ent), source);
		}

		const features = ent.classFeatures.slice(0, level).flat();
		const subclassLevel = ent.classFeatures.findIndex(it => it.some(feature => feature.gainSubclassFeature)) + 1;
		if (subclassLevel && subclassLevel <= level) {
			const [picked] = this.choose({
				id: `${source.id}/subclass`,
				label: ent.subclassTitle ?? "Subclass",
				kind: "subclass",
				options: () => this.books.subclasses(ref).map(it => ({value: subclassRef(it), label: it.name, ent: it})),
			}, {...source, at: subclassLevel});
			cls.subclass = picked ? this.books.subclass(ref, picked) : null;
			if (picked && !cls.subclass) this.missing.push({kind: "subclass", ref: picked});
		}

		this.#readProgressions(ent, source);
		const isOptional = it => it.isClassFeatureVariant && !featureRules.given[ref]?.includes(it.name);
		const optional = features.filter(isOptional);
		const replaced = this.#replacedBy(optional, source);
		for (const feature of features) {
			if (isOptional(feature) || replaced.includes(baseName(feature.name)) || (feature.gainSubclassFeature && !feature.gainSubclassFeatureHasContent)) continue;
			if (/^ability score improvement$/i.test(feature.name)) this.#chooseIncrease(feature.level, source);
			else this.#addFeature(feature, {...source, at: feature.level}, {kind: "class", ent: feature, all: featureRules.class[ref], hasProgression: !!ent.optionalfeatureProgression});
		}
		if (optional.length) this.#chooseOptionalFeatures(optional, source, featureRules.class[ref]);
		this.#readSpells(ent.additionalSpells, source);
		if (cls.subclass) this.#readSubclass(cls, source);
	}

	#readSubclass (cls, {level}) {
		const {subclass: ent, ref} = cls;
		const source = {id: `${cls.id}/${subclassRef(ent)}`, step: "class", label: ent.name, level};
		this.#readProgressions(ent, source);
		const all = featureRules.subclass[`${ref}/${subclassRef(ent)}`];
		const features = ent.subclassFeatures.flat().filter(it => it.level <= level).flatMap(group => {
			// The features of a level come together in one text, which starts with an introduction
			const inner = (group.entries ?? []).filter(it => it.name && it.level);
			return inner.length ? inner : [group];
		});
		const optional = features.filter(it => it.isClassFeatureVariant);
		const replaced = this.#replacedBy(optional, source);
		for (const feature of features) {
			const name = feature.name ?? ent.name;
			if (!feature.isClassFeatureVariant && !replaced.includes(baseName(name))) this.#addFeature({...feature, name}, {...source, at: feature.level}, {kind: "class", ent: feature, all, hasProgression: !!ent.optionalfeatureProgression});
		}
		if (optional.length) this.#chooseOptionalFeatures(optional, source, {...featureRules.class[ref], ...all});
		this.#readSpells(ent.additionalSpells, source);
		this.#readGrants(getOwnRules(ent), source);
	}

	/** The proficiencies of a class: lists of names and links, sometimes with a structured version next to them. */
	#readClassProficiencies (given, source) {
		if (!given) return;
		// A custom class only has the text of what players choose
		const toolChoice = txt => TOOL_CHOICES.find(([it]) => it === txt)?.[1];
		const nameOf = it => toolChoice(it) ? it : typeof it === "string" ? /\{@item ([^|}]+)/.exec(it)?.[1] ?? it : it.optional ? null : it.proficiency;
		for (const [key, plural, kind] of [["armorProficiencies", "armor", "armor"], ["weaponProficiencies", "weapons", "weapon"], ["toolProficiencies", "tools", "tool"]]) {
			if (given[key]) this.#readProficiencies(kind, given[key], source, key);
			else {
				const texts = (given[plural] ?? []).map(nameOf).filter(Boolean);
				for (const name of texts.filter(it => !toolChoice(it))) this.#grant(kind, kind === "armor" ? name.replace(/ armor$/, "") : name, source.label);
				const chosen = Object.assign({}, ...texts.map(toolChoice));
				if (Object.keys(chosen).length) this.#readProficiencies(kind, [chosen], source, key);
			}
		}
		this.#readProficiencies("skill", given.skills, source, "skills");
	}

	/** Fighting styles, invocations, metamagic and the like, and the feats that a class or subclass gives. */
	#readProgressions (ent, source) {
		for (const {name, featureType, progression} of ent.optionalfeatureProgression ?? []) {
			const count = atLevel(progression, source.level);
			if (!count) continue;
			const own = {...source, at: firstLevel(progression)};
			const isLike = it => [it.featureType].flat().some(type => featureType.includes(type));
			const id = `${source.id}/${name}`;
			const picked = this.choose({
				id,
				label: name,
				kind: "option",
				count,
				options: () => this.books.list("optionalfeature").filter(isLike).flatMap(it => this.#optionsFrom(it)).map(it => ({...it, isUnmet: !this.#isMet(it.ent, source.level) || it.level > source.level})),
			}, own);
			for (const ref of picked) {
				const option = this.#find("optionalfeature", ref);
				if (option) this.#addWhole(this.#copyOf(option, ref), {...own, id: `${id}/${ref}`, label: name}, "optionalfeature", ref);
			}
		}
		for (const {name, category, progression} of ent.featProgression ?? []) {
			const count = atLevel(progression, source.level);
			const categories = [category].flat();
			if (count) this.#chooseFeat({id: `${source.id}/${name}`, label: name, count, options: it => categories.includes(it.category)}, {...source, at: firstLevel(progression)});
		}
	}

	/** An infusion that makes a copy of a magic item is an option for each of them, as it can be learned several times. */
	#optionsFrom (ent) {
		const value = refOf(ent);
		if (!featureRules.optionalfeature[value]?.infusion?.isCopy) return [{value, label: ent.name, ent}];
		const listed = ent.entries.filter(it => it.type === "table").flatMap(({caption, rows}) => rows.map(([cell]) => ({ref: `${/\{@item ([^}]+)\}/.exec(cell)?.[1] ?? cell}`, level: Number(/\d+/.exec(caption)?.[0])})));
		const found = listed.map(({ref, level}) => ({item: this.books.get("item", ref.includes("|") ? ref : `${ref}|dmg`), level})).filter(it => it.item);
		const common = this.books.list("item").filter(it => it.rarity === "common" && !["P", "SC"].includes(it.type?.split("|")[0]) && !found.some(({item}) => item.name === it.name)).map(item => ({item, level: 2}));
		return [...found, ...common].map(({item, level}) => ({value: `${value}#${refOf(item)}`, label: item.name, ent: item, level, note: level > 2 ? `Copy, level ${level}` : "Copy"}));
	}
	/** The infusion with the item it copies, by which it goes then. */
	#copyOf (ent, ref) {
		const item = this.books.get("item", ref.split("#")[1]);
		return item ? {...ent, name: item.name, entries: item._fullEntries ?? item.entries ?? []} : ent;
	}

	/** The names of the features that the picked optional ones take the place of. */
	#replacedBy (optional, {id}) {
		const picked = this.character.picks[`${id}/optional`] ?? [];
		return optional.filter(it => picked.includes(optionalValue(it))).map(replacedBy).filter(Boolean);
	}

	#chooseOptionalFeatures (features, source, all) {
		const id = `${source.id}/optional`;
		const options = features.map(it => ({value: optionalValue(it), label: it.name, note: [`Level ${it.level}`, replacedBy(it) && `instead of ${replacedBy(it)}`].filter(Boolean).join(" · "), ent: it}));
		const picked = this.choose({id, label: "Optional features", kind: "option", count: options.length, isOptional: true, options: () => options}, source);
		for (const {value, ent} of options) if (picked.includes(value)) this.#addFeature(ent, source, {kind: "class", ent, all});
	}

	/** +2 to one score, +1 to two, or a feat. */
	#chooseIncrease (level, source) {
		const id = `${source.id}/asi/${level}`;
		const picks = this.character.picks[id] ?? [];
		const isFeat = picks.some(isRef);
		this.choices.push({
			id,
			step: "class",
			at: level,
			from: source.label,
			label: "Stats or a feat",
			kind: "asi",
			count: isFeat ? 1 : 2,
			picked: picks,
			missing: isFeat ? 0 : Math.max(0, 2 - picks.length),
			options: () => this.#featOptions(),
		});
		if (isFeat) this.#readFeat(picks[0], {...source, id, at: level});
		else for (const ability of picks) this.increases.push({ability, value: 1, max: 20, from: `${source.label} ${level}`});
	}

	/* ----- Feats ----- */

	#featOptions (filter = it => !["FS", "EB"].some(kind => it.category?.startsWith(kind))) {
		const isOption = Array.isArray(filter) ? null : filter;
		const all = isOption ? this.books.list("feat").filter(it => isOption(it) && !/^ability score improvement$/i.test(it.name)) : filter.map(ref => this.books.get("feat", ref)).filter(Boolean);
		return all.map(it => ({value: refOf(it), label: it.name, ent: it, isUnmet: !this.#isMet(it, this.level)}));
	}

	/** `options` are refs, or tell which feats can be picked. */
	#chooseFeat ({id, label, count = 1, options}, source) {
		const picked = this.choose({id, label, kind: "feat", count, options: () => this.#featOptions(options)}, source);
		for (const ref of picked) this.#readFeat(ref, {...source, id});
	}

	#readFeat (ref, source) {
		const ent = this.#find("feat", ref);
		if (!ent) return;
		const own = {...source, id: `${source.id}/${ref}`, label: ent.name, level: this.level};
		this.#addWhole(ent, own, "feat");
		const [ability] = ent.ability ?? [];
		if (!ability) return;
		const max = ability.max ?? 20;
		const {from, count = 1, amount = 1} = ability.choose ?? {};
		for (const [id] of ABILITIES) if (ability[id]) this.increases.push({ability: id, value: ability[id], max, from: ent.name});
		if (!from) return;
		const picked = this.choose({id: `${own.id}/ability`, label: `+${amount} to`, count, options: () => from.map(it => ({value: it, label: ABILITY_NAMES[it]}))}, own);
		for (const id of picked) this.increases.push({ability: id, value: amount, max, from: ent.name});
	}

	/** A feat or optional feature: it is a feature itself, and can give anything. */
	#addWhole (ent, source, kind, ref = refOf(ent)) {
		const rules = getOwnRules(ent) ?? featureRules[kind][ref.split("#")[0]];
		this.#addFeature(ent, {...source, id: source.id}, {kind, ent, rules, id: source.id, ref});
		this.#readGrants(ent, source);
		this.#readProgressions({...ent, featProgression: null}, {...source, level: this.level});
	}

	/** Whether the level in the prerequisites is reached. The others are shown, and left to the player. */
	#isMet (ent, level) {
		return !ent.prerequisite?.length || ent.prerequisite.some(it => (it.level?.level ?? it.level ?? 0) <= level);
	}

	/* ----- Features ----- */

	/** `all` are the rules of the class or subclass by the name of the feature, which its parts can have too. */
	#addFeature ({name, entries = [], consumes}, source, {kind, ent = null, all = null, rules = all?.[name] ?? getOwnRules(ent), hasProgression = false, id = `${source.id}/${name}`, ref = null}) {
		rules = this.#fillElement(rulesAt(rules, source.level), source);
		if (kind === "class") {
			// The text of the first one already says what it becomes at higher levels
			const before = this.features.find(it => it.sourceId === source.id && baseName(it.name) === baseName(name));
			if (before && !rules?.expertise) {
				if (name !== baseName(name)) before.name = name;
				return;
			}
		}
		const parts = [];
		entries = splitParts(entries, Array.isArray(rules?.parts) ? rules.parts : Object.keys(rules?.parts ?? {}), parts);
		if (this.features.some(it => it.id === id)) id += `/${ent?.level ?? this.features.length}`;
		const feature = {id, name, kind, from: source.label, level: ent?.level ?? null, book: ent?.source ?? null, entries, classLevel: source.level, classId: source.id.startsWith("class/") ? source.id : null, sourceId: source.id, ref, cost: rules?.cost === undefined ? consumes : rules.cost, activation: rules?.activation};
		this.features.push(feature);
		if (rules) {
			this.#addBonuses(rules, source, feature);
			this.#readGrants(rules, {...source, id, label: name});
			if (this.character.state.on.includes(id)) this.#readGrants(rules.whileOn, {...source, id, label: name});
			if (isRaging(this.character)) this.#readGrants(rules.whileRaging, {...source, id, label: name});
		}
		this.#readOptions(feature, source, {kind, hasProgression});
		for (const part of parts) this.#addFeature(part, source, {kind, ent: {level: feature.level, source: feature.book}, all, rules: rules?.parts?.[part.name] ?? all?.[part.name], id: `${id}/${part.name}`});
	}

	/** A type of damage that is picked once, and that rules can name from then on: "$ancestry". */
	#fillElement (rules, source) {
		if (!rules) return rules;
		if (rules.element) {
			const {key, label, from, by, values} = rules.element;
			const [picked] = by ? this.character.picks[`${source.id}/${by}`] ?? [] : this.choose({id: `${source.id}/${key}`, label, options: () => from.map(it => ({value: it, label: sentence(it)}))}, source);
			this.elements[key] = by ? values[picked] : picked;
		}
		const text = JSON.stringify(rules);
		return text.includes("$") ? JSON.parse(text.replace(/\$(\w+)/g, (_, key) => this.elements[key] ?? "")) : rules;
	}

	/** Without a feature, they are of the race or Aspiration as a whole: that becomes a feature then, which `isPlain` leaves out of the cards. */
	#addBonuses (rules, source, feature = null) {
		if (!rules) return;
		const {bonuses, uses, weapons, unarmed, attacks, masteries, kinds} = rules;
		if (!feature && (bonuses || uses || weapons || unarmed || attacks)) this.features.push(feature = {id: source.id, name: source.label, from: source.label, entries: [], isPlain: true, classLevel: source.level, classId: null});
		if (feature) for (const key of KEPT_RULES) if (rules[key] !== undefined) feature[key] = rules[key];
		for (const {key, label, count, filter} of kinds?.picks ?? []) {
			const picked = count ? this.#chooseProficiencies({kind: "weapon", filter, count, id: `${source.id}/${kinds.mark}/${key}`, label}, source) : [];
			(this.weaponKinds[kinds.mark] ??= []).push(...picked.map(it => it.slice(it.indexOf("/") + 1)));
		}
		if (!masteries) return;
		const options = () => [...new Set(this.books.list("item").filter(it => it._isKind && it.mastery).map(it => it.name))].map(name => ({value: lower(name), label: name}));
		for (const name of this.choose({id: `${source.id}/mastery`, label: "Weapon masteries", kind: "proficiency", count: masteries, options}, source)) this.#grant("mastery", name, source.label);
	}

	/** "Choose one of the following" inside the text of a feature. What is picked becomes a feature of its own. */
	#readOptions (feature, source, {kind, hasProgression}) {
		const find = list => {
			for (const it of list ?? []) {
				if (it?.type === "options" && it.count) return it;
				const inner = it?.entries && it.type !== "options" ? find(it.entries) : null;
				if (inner) return inner;
			}
			return null;
		};
		const found = find(feature.entries);
		if (!found) return;
		const without = list => list.filter(it => it !== found).map(it => it?.entries ? {...it, entries: without(it.entries)} : it);
		feature.entries = without(feature.entries);
		if (hasProgression && found.entries.some(it => it.source)) return; // a list of optional features, which the class already lets the player pick
		const options = found.entries.filter(it => it.name);
		const id = `${feature.id}/option`;
		const picked = this.choose({id, label: feature.name, kind: "option", count: found.count, options: () => options.map(it => ({value: it.name, label: it.name, ent: it}))}, source);
		for (const option of options) {
			if (picked.includes(option.name)) this.#addFeature(option, {...source, id: feature.id}, {kind, ent: {...option, level: feature.level, source: feature.book}, rules: featureRules.option[`${feature.name}/${option.name}`]});
		}
	}

	/* ----- What things give ----- */

	#grant (kind, name, from) { this.grants.push({kind, name: lower(name).split("|")[0], from}); }

	#readGrants (ent, source) {
		if (!ent) return;
		for (const [key, kind] of Object.entries(PROFICIENCIES)) this.#readProficiencies(kind, ent[key], source, key);
		this.#readProficiencies("any", ent.skillToolLanguageProficiencies, source, "proficiencies");
		this.#readProficiencies("expertise", ent.expertise, source, "expertise");
		for (const kind of DEFENSES) this.#readDefenses(kind, ent[kind], source);
		for (const kind of SENSES) if (typeof ent[kind] === "number") this.#addSense(kind, ent[kind], source);
		for (const senses of ent.senses ?? []) for (const [kind, feet] of Object.entries(senses)) if (typeof feet === "number") this.#addSense(lower(kind), feet, source); // also those of custom books
		for (const [i, {count = 1, from}] of (ent.picks ?? []).entries()) this.#chooseProficiencies({kind: "pick", from, count, id: `${source.id}/picks${i || ""}`}, source);
		for (const [i, feats] of (ent.feats ?? []).entries()) {
			const {any, anyFromCategory, ...given} = feats;
			for (const ref of Object.keys(given)) this.#readFeat(ref, source);
			if (any || anyFromCategory) this.#chooseFeat({id: `${source.id}/feat${i || ""}`, label: "Feat", count: any ?? anyFromCategory.count ?? 1, options: anyFromCategory ? it => [anyFromCategory.category].flat().includes(it.category) : undefined}, source);
		}
		this.#readSpells(ent.additionalSpells, source);
	}

	#addSense (kind, feet, source) { this.grants.push({kind, name: `${feet}`, from: source.label}); }

	#readDefenses (kind, list, source) {
		for (const it of list ?? []) {
			if (typeof it === "string") it && this.#grant(kind, it, source.label);
			else if (it.choose) {
				const label = {resist: "Resistance", immune: "Immunity"}[kind] ?? sentence(kind);
				const picked = this.choose({id: `${source.id}/${kind}`, label, count: it.choose.count ?? 1, options: () => it.choose.from.map(name => ({value: name, label: sentence(name)}))}, source);
				picked.forEach(name => this.#grant(kind, name, source.label));
			}
		}
	}

	/** `list` is one object as the books have it, {"history": true, "choose": {from, count}, "anyTool": 1}, or several to pick one of. */
	#readProficiencies (kind, list, source, key) {
		if (!list?.length) return;
		let [given] = list;
		if (list.length > 1) {
			const options = list.map((it, i) => ({value: `${i}`, label: describe(it)}));
			const [picked] = this.choose({id: `${source.id}/${key}/which`, label: KIND_LABELS[kind] ?? "Proficiencies", options: () => options}, source);
			if (picked === undefined) return;
			given = list[picked] ?? {};
		}
		for (const [name, val] of Object.entries(given)) {
			if (val === true && name !== "other") this.#grant(kind, name, source.label);
			else if (name === "all") this.grants.push({kind, name: "", filter: val.fromFilter, from: source.label});
			else if (name === "choose") for (const [i, it] of [val].flat().entries()) this.#chooseProficiencies({kind, from: it.from, filter: it.fromFilter, count: it.count ?? 1, id: `${source.id}/${key}${i || ""}`}, source);
			else if (typeof val === "number") this.#chooseProficiencies({kind, from: [name], count: val, id: `${source.id}/${key}/${name}`}, source);
		}
	}

	/** The picks are "skill/stealth" and the like, as some choices are between a skill and a tool. */
	#chooseProficiencies ({kind, from, filter, count, id, label = null}, source) {
		const options = () => filter ? this.books.weaponKinds().filter(it => matchesWeapon(it, filter)).map(it => ({value: `weapon/${lower(it.name)}`, label: it.name})) : withoutDoubles(from.flatMap(it => this.#proficiencyOptions(kind, it)));
		// "tool/any" and the like: a list that is all of one kind goes by that
		const isPick = kind === "pick";
		const kinds = isPick ? [...new Set(from.map(it => it.split("/")[0]))] : [kind];
		if (kinds.length === 1) [kind] = kinds;
		const [first] = isPick && from.length > 1 ? [] : from ?? [];
		label ??= ANY_LABELS[first?.split("/").at(-1)] ?? (from?.length > 1 && from.every(it => it.startsWith("any")) ? "Skills or tools" : KIND_LABELS[kind] ?? "Proficiencies");
		const picked = this.choose({id, label, kind: "proficiency", count, options, allowsOther: kind === "language" || kind === "tool" ? kind : null}, source);
		for (const it of picked) {
			const at = it.indexOf("/");
			this.#grant(kind === "expertise" ? "expertise" : it.slice(0, at), it.slice(at + 1), source.label);
		}
		return picked;
	}

	#proficiencyOptions (kind, name) {
		if (kind === "pick" || name.includes("/")) {
			const [type, own] = name.split(/\/(.*)/s);
			return this.#proficiencyOptions(type, own.split("|")[0]).map(it => ({...it, label: FULL_LABELS[type]?.(own.split("|")[0]) ?? it.label}));
		}
		const as = (type, names) => names.map(it => ({value: `${type}/${it}`, label: sentence(it)}));
		const allTools = key => [...TOOLS[key], ...this.books.ownTools().filter(it => isToolFor(it, key)).map(it => lower(it.name))];
		if (name === "any" && kind === "weapon") return as("weapon", this.books.weaponKinds().map(it => lower(it.name)));
		if (name === "anyProficientSkill") return as("skill", [...new Set(this.grants.filter(it => it.kind === "skill").map(it => it.name))].sort());
		if (name === "anyProficientTool") return as("tool", [...new Set(this.grants.filter(it => it.kind === "tool").map(it => it.name))].sort());
		if (name === "anySkill" || (name === "any" && kind === "skill")) return as("skill", Object.keys(SKILLS));
		if (TOOLS[name] || (name === "any" && kind === "tool")) return as("tool", allTools(TOOLS[name] ? name : "anyTool"));
		if (kind === "language" || name === "anyLanguage") {
			if (name === "other") return [];
			const type = {anyStandard: ["standard"], anyExotic: ["exotic", "rare"], anyRare: ["rare"]}[name];
			if (!type && !name.startsWith("any")) return as("language", [name]);
			return as("language", [...new Set(this.books.list("language").filter(it => !type || type.includes(it.type)).map(it => lower(it.name)))]);
		}
		if (kind === "save") return [{value: `save/${name}`, label: ABILITY_NAMES[name]}];
		return as(kind === "any" || kind === "expertise" ? name in SKILLS ? "skill" : "tool" : kind, [name]);
	}

	/* ----- Spells that come with something ----- */

	#readSpells (groups, source) {
		if (!groups?.length) return;
		let list = groups;
		if (groups.length > 1) {
			const options = groups.map((it, i) => ({value: it.name ?? `${i}`, label: it.name ?? `List ${i + 1}`}));
			const [picked] = this.choose({id: `${source.id}/spells/which`, label: "Spells of", options: () => options}, source);
			list = groups.filter((it, i) => options[i].value === picked);
		}
		for (const group of list) {
			let {ability = null} = group;
			if (ability?.choose) [ability = null] = this.choose({id: `${source.id}/spells/ability`, label: "Spellcasting ability", options: () => group.ability.choose.map(it => ({value: it, label: ABILITY_NAMES[it]}))}, source);
			for (const mode of ["innate", "known", "prepared", "expanded"]) {
				for (const [key, val] of Object.entries(group[mode] ?? {})) this.#readSpellList(val, {mode, key, ability: ability === "inherit" ? null : ability, resource: group.resourceName, source});
			}
		}
	}

	/** `key` is the level it comes with, "s3" for the level of spells that can be cast, or "_" for always. */
	#readSpellList (val, {mode, key, ability, resource, source}) {
		if (/^\d+$/.test(key) && Number(key) > source.level) return;
		const spellLevel = /^s(\d)$/.exec(key)?.[1];
		if (mode === "expanded") {
			for (const it of val) this.extraSpells.push({id: source.id, ref: typeof it === "string" ? it : null, filter: it.all ?? null, spellLevel: Number(spellLevel ?? 0)});
			return;
		}
		const read = (list, use, path) => list.forEach((it, i) => {
			const grant = ref => this.spells.push({ref, mode, use, ability, from: source.label, id: source.id, spellLevel: Number(spellLevel ?? 0)});
			if (typeof it === "string") return grant(it);
			const {choose, count = choose?.count ?? 1} = it;
			const id = `${source.id}/spells/${path}${i || ""}`;
			this.choose({id, label: typeof choose === "string" && /level=0(\||$)/.test(choose) ? "Cantrips" : "Spells", kind: "spell", count, options: () => this.spellOptions(typeof choose === "string" ? {filter: choose} : {refs: choose.from})}, {...source, step: "spells"}).forEach(grant);
		});
		if (Array.isArray(val)) return read(val, null, `${mode}/${key}`);
		for (const [how, inner] of Object.entries(val)) {
			const path = `${mode}/${key}/${how}`;
			if (Array.isArray(inner)) read(inner, how === "_" ? null : {[how]: true}, path); // will, ritual
			else for (const [amount, list] of Object.entries(inner)) read(list, how === "resource" ? {resource, cost: Number(amount)} : {max: amount.replace(/e$/, ""), per: how === "daily" ? "long" : "short"}, `${path}/${amount}`);
		}
	}

	/** Spells to pick from: some given by name, or all that match a filter as the books have it ("level=0;1|class=Wizard"). */
	spellOptions ({refs = null, filter = null, isLike = () => true}) {
		const all = refs ? refs.map(it => this.books.get("spell", it)).filter(Boolean) : this.books.list("spell").filter(it => (!filter || matchesFilter(it, filter, this.books)) && isLike(it));
		return all.map(it => ({value: refOf(it), label: it.name, ent: it}));
	}
}

export const isRaging = ({state}) => state.on.some(it => it.endsWith("/Rage"));

/** Take the parts out of a text that are features of their own: those with one of the `names`, and those that spend something. They go to `out`. */
function splitParts (entries, names, out) {
	return (entries ?? []).flatMap(it => {
		if (!it || typeof it !== "object" || (it.type === "options" && it.count)) return [it];
		const inside = it.entries ?? (it.entry ? [it.entry] : null);
		if (it.name && inside && (names.includes(it.name) || it.consumes)) {
			out.push({name: it.name, consumes: it.consumes, entries: splitParts(inside, names, out)});
			return [];
		}
		if (it.entries) return [{...it, entries: splitParts(it.entries, names, out)}];
		if (!it.items) return [it];
		const items = splitParts(it.items, names, out);
		return items.length ? [{...it, items}] : [];
	});
}

const withoutDoubles = options => options.filter((it, i) => options.findIndex(({value}) => value === it.value) === i);

/** The rules that the Faleria Editor stores with an entry of a custom book. */
export const getOwnRules = ent => ent?.foundryFlags?.faleria;

/** "Artisan's tools", or "History, one of your choice" */
function describe (given) {
	return Object.entries(given).map(([name, val]) => ANY_LABELS[name] ?? (name === "choose" ? "Your choice" : name.startsWith("any") ? `Any ${val}` : sentence(name))).join(", ");
}

/** Whether a spell matches one of the site's filters. Parts of it that aren't about the spell itself are ignored. */
export function matchesFilter (spell, filter, books) {
	return filter.split("|").every(part => {
		const [key, list = ""] = part.split("=");
		const vals = lower(list).split(";").map(it => it.trim());
		const isAny = test => vals.some(it => it.startsWith("!") ? !test(it.slice(1)) : test(it));
		switch (lower(key).trim()) {
			case "level": return isAny(it => Number(it) === spell.level);
			case "name": return isAny(it => it === lower(spell.name));
			case "class": return isAny(it => books.classesOf(spell).has(it));
			case "school": return isAny(it => [lower(spell.school), lower(SCHOOLS[spell.school])].includes(it));
			case "damage type": return isAny(it => !!spell.damageInflict?.includes(it));
			case "spell attack": return !!spell.spellAttack?.length;
			case "components & miscellaneous": return vals.every(it => it !== "ritual" || spell.meta?.ritual);
			default: return true;
		}
	});
}
export const SCHOOLS = {A: "Abjuration", C: "Conjuration", D: "Divination", E: "Enchantment", V: "Evocation", I: "Illusion", N: "Necromancy", S: "Soulamancy", T: "Transmutation"};
