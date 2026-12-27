import {h} from "./dom.js";

/**
 * An icon and a color for each damage type, condition, skill, ability, creature type, school of magic, rarity, and way of using something.
 * Icons are from the icon font that the site already uses; a color is a hue (0-360) and how strong it is (0-0.2).
 */

const [STR, DEX, CON, INT, WIS, CHA] = [[28, 0.13], [150, 0.11], [60, 0.09], [262, 0.13], [205, 0.09], [335, 0.13]];

const SYMBOLS = {
	damage: {
		acid: ["droplet", 122, 0.15],
		bludgeoning: ["hammer", 60, 0.03],
		cold: ["snowflake", 225, 0.11],
		fire: ["fire", 38, 0.17],
		force: ["burst", 300, 0.15],
		lightning: ["bolt", 268, 0.17],
		necrotic: ["skull", 165, 0.05],
		piercing: ["bow-arrow", 60, 0.03],
		poison: ["skull-crossbones", 145, 0.14],
		psychic: ["brain", 350, 0.15],
		radiant: ["sun", 82, 0.13],
		slashing: ["axe", 60, 0.03],
		thunder: ["waveform", 195, 0.09],
	},
	condition: {
		blinded: ["eye-slash", 250, 0.04],
		charmed: ["heart", 350, 0.15],
		deafened: ["ear-deaf", 250, 0.04],
		disease: ["virus", 122, 0.12],
		exhaustion: ["battery-low", 60, 0.06],
		frightened: ["face-scream", 300, 0.13],
		grappled: ["hand-back-fist", 38, 0.1],
		incapacitated: ["ban", 28, 0.1],
		invisible: ["ghost", 215, 0.06],
		paralyzed: ["bolt", 268, 0.15],
		petrified: ["monument", 80, 0.04],
		poisoned: ["skull-crossbones", 145, 0.14],
		prone: ["person-falling", 60, 0.08],
		restrained: ["link", 38, 0.07],
		stunned: ["dizzy", 82, 0.13],
		unconscious: ["bed", 262, 0.08],
	},
	skill: {
		"athletics": ["dumbbell", ...STR],
		"acrobatics": ["person-running", ...DEX],
		"sleight of hand": ["hand-sparkles", ...DEX],
		"stealth": ["hood-cloak", ...DEX],
		"arcana": ["wand-magic-sparkles", ...INT],
		"history": ["scroll", ...INT],
		"investigation": ["magnifying-glass", ...INT],
		"nature": ["leaf", ...INT],
		"religion": ["place-of-worship", ...INT],
		"animal handling": ["paw", ...WIS],
		"insight": ["lightbulb", ...WIS],
		"medicine": ["staff-snake", ...WIS],
		"perception": ["eye", ...WIS],
		"survival": ["campground", ...WIS],
		"deception": ["mask", ...CHA],
		"intimidation": ["face-angry-horns", ...CHA],
		"performance": ["music", ...CHA],
		"persuasion": ["comments", ...CHA],
	},
	ability: {
		strength: ["dumbbell", ...STR],
		dexterity: ["person-running", ...DEX],
		constitution: ["heart-pulse", ...CON],
		intelligence: ["brain", ...INT],
		wisdom: ["eye", ...WIS],
		charisma: ["comments", ...CHA],
	},
	school: {
		abjuration: ["shield-halved", 230, 0.13],
		conjuration: ["hat-wizard", 60, 0.13],
		divination: ["eye", 205, 0.1],
		enchantment: ["heart", 350, 0.15],
		evocation: ["burst", 28, 0.16],
		illusion: ["ghost", 300, 0.13],
		necromancy: ["skull", 145, 0.12],
		soulamancy: ["hand-holding-magic", 185, 0.11],
		transmutation: ["arrows-rotate", 82, 0.12],
	},
	/** What it takes to use something in combat, each with a shape of its own. */
	use: {
		action: ["circle", 150, 0.13],
		bonus: ["triangle", 52, 0.16],
		reaction: ["star-of-life", 300, 0.17],
		other: ["feather", 235, 0.05],
		mythic: ["crown", 75, 0.13],
		lair: ["dungeon", 35, 0.11],
		passive: ["infinity", 235, 0.02],
		move: ["shoe-prints", 205, 0.09],
		summon: ["paw", 60, 0.08],
		time: ["hourglass-half", 235, 0.03],
		concentration: ["brain-circuit", 225, 0.14],
		ritual: ["book-sparkles", 340, 0.12],
	},
	rarity: {
		"common": ["gem", 250, 0.02],
		"uncommon": ["gem", 145, 0.14],
		"rare": ["gem", 255, 0.15],
		"very rare": ["gem", 300, 0.16],
		"legendary": ["gem", 60, 0.15],
		"artifact": ["gem", 28, 0.17],
	},
	creature: {
		aberration: ["eye", 300, 0.12],
		beast: ["paw", 60, 0.08],
		celestial: ["sun", 82, 0.13],
		construct: ["gear", 250, 0.04],
		dragon: ["dragon", 28, 0.16],
		elemental: ["tornado", 205, 0.1],
		fey: ["sparkles", 335, 0.13],
		fiend: ["face-angry-horns", 28, 0.16],
		giant: ["mountain", 80, 0.05],
		humanoid: ["user", 262, 0.1],
		monstrosity: ["spider", 60, 0.06],
		ooze: ["droplet", 122, 0.15],
		plant: ["leaf", 145, 0.13],
		undead: ["skull", 165, 0.05],
	},
};

/** The [icon, hue, strength] of something, or undefined. `kind` is one of the above. */
const find = (kind, name) => typeof name === "string" ? SYMBOLS[kind]?.[name.toLowerCase()] : undefined;

/** Its icon, or null if it has none. */
export function symbol (kind, name) {
	const found = find(kind, name);
	return found ? colored(h("i", {class: `fas fa-${found[0]} symbol`, ariaHidden: "true"}), kind, name) : null;
}

/** Give an element the color of something: `is-colored` ones use --hue and --strength (see style.css). */
export function colored (el, kind, name) {
	const found = find(kind, name);
	if (!found) return el;
	el.classList.add("is-colored");
	el.style.setProperty("--hue", found[1]);
	el.style.setProperty("--strength", found[2]);
	return el;
}
