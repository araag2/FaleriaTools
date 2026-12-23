/**
 * Bonuses and uses: the two small formats with which features, items and players change the numbers of a character.
 *   {to: "ac", value: 1, when: "armor"}      see TARGETS and CONDITIONS
 *   {max: "prof", per: "long"}               see RESTS; `short: 1` gives some of them back on a short rest
 * A value is a number or a formula: "10 + dex + con", "prof", "level / 2", "max(1, cha)", "'Rage Damage'" (a column of the class table).
 */

/** What a bonus can go to. Skills and saves of one ability are "skill.stealth" and "save.dex"; the highest a score can be is "con.max". */
export const TARGETS = [
	["ac", "Armor class"], ["ac.base", "Armor class without armor"], ["hp", "Hit points"], ["initiative", "Initiative"], ["speed", "Speed"],
	["speed.fly", "Flying speed"], ["speed.swim", "Swimming speed"], ["speed.climb", "Climbing speed"],
	["save", "All saving throws"], ["skill", "All skills"], ["attack", "All attacks"], ["damage", "Damage of all attacks"],
	["attack.melee", "Melee attacks"], ["damage.melee", "Damage of melee attacks"], ["attack.ranged", "Ranged attacks"], ["damage.ranged", "Damage of ranged attacks"],
	["spell.attack", "Spell attacks"], ["spell.dc", "Spell save DC"], ["passive.perception", "Passive perception"],
];

export const CONDITIONS = [
	["armor", "Wearing armor"], ["no armor", "Without armor"], ["no heavy armor", "Without heavy armor"], ["shield", "Holding a shield"], ["no shield", "Without a shield"],
	["on", "While switched on"],
];

export const RESTS = [["short", "Short rest"], ["long", "Long rest"], ["day", "Day"], ["turn", "Turn"], ["never", "Never by itself"]];

const TOKEN = /\s*(?:(\d+)|([a-z][a-z.]*)|'([^']*)'|([-+*/(),]))/iy;

function tokenize (text) {
	const out = [];
	TOKEN.lastIndex = 0;
	while (TOKEN.lastIndex < text.trimEnd().length) {
		const m = TOKEN.exec(text);
		if (!m) throw new Error(`"${text}" isn't a formula.`);
		const [, number, name, column, sign] = m;
		out.push(number ? {number: Number(number)} : name || column !== undefined ? {name: name?.toLowerCase() ?? `'${column}`} : {sign});
	}
	return out;
}

const FUNCTIONS = {min: Math.min, max: Math.max};

/** The value of a formula, whole and rounded down. `lookup(name)` gives the value of a name; a column of the class table starts with a quote. */
export function calculate (formula, lookup) {
	if (typeof formula === "number") return formula;
	const tokens = tokenize(`${formula ?? 0}`);
	let at = 0;
	const isNext = (...signs) => signs.includes(tokens[at]?.sign);
	const expect = sign => { if (tokens[at++]?.sign !== sign) throw new Error(`"${formula}" isn't a formula.`); };
	const value = () => {
		const token = tokens[at++];
		if (token?.number != null) return token.number;
		if (token?.sign === "-") return -value();
		if (token?.sign === "(") {
			const out = sum();
			expect(")");
			return out;
		}
		if (token?.name && FUNCTIONS[token.name] && isNext("(")) {
			const args = [];
			do { at++; args.push(sum()); } while (isNext(","));
			expect(")");
			return FUNCTIONS[token.name](...args);
		}
		const found = token?.name ? lookup(token.name) : undefined;
		if (found === undefined) throw new Error(`"${formula}" isn't a formula.`);
		return found;
	};
	const product = () => {
		let out = value();
		while (isNext("*", "/")) out = tokens[at++].sign === "*" ? out * value() : Math.floor(out / value());
		return out;
	};
	const sum = () => {
		let out = product();
		while (isNext("+", "-")) out += tokens[at++].sign === "+" ? product() : -product();
		return out;
	};
	const out = sum();
	if (at < tokens.length) throw new Error(`"${formula}" isn't a formula.`);
	return Math.floor(out);
}

/** A number and where it comes from: [["Base", 10], ["Dexterity", 3]]. */
export class Total {
	parts = [];
	constructor (...parts) { parts.forEach(it => this.add(...it)); }
	add (label, value) {
		if (value) this.parts.push([label, value]);
		return this;
	}
	get value () { return this.parts.reduce((sum, [, value]) => sum + value, 0); }
}
