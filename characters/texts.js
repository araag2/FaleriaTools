import {ABILITY_NAMES, requirementsOf, sentence, spellLevelName} from "./model/rules.js";
import {colored} from "../tools/shared/symbols.js";
import {crOf} from "./model/creatures.js";
import {DAMAGE_TYPES} from "./model/equipment.js";
import {h} from "../tools/shared/dom.js";
import {weightButton} from "./view.js";
import {damageTypesOf} from "./model/item-kinds.js";

/** The texts of the books as elements, and short facts about entries. Only this file and books.js use the site's own code. */

const {DataLoader, Parser, Renderer, UrlUtil} = globalThis;

const FORBIDDEN = "script, style, link, meta, base, iframe, object, embed, form, svg, math, .ve-rd__h-toggle";
const isSafeAddress = txt => {
	try {
		return ["http:", "https:"].includes(new URL(txt, document.baseURI).protocol) || /^data:image\/(png|jpeg|gif|webp);/.test(txt);
	} catch {
		return false;
	}
};
/** Leave out everything that does something by itself: a character can come from someone else, and links open here instead of on the site. */
function clean (root) {
	root.querySelectorAll(FORBIDDEN).forEach(it => it.remove());
	for (const el of root.querySelectorAll("*")) {
		for (const {name, value} of [...el.attributes]) {
			if (/^on/i.test(name) || name === "title" || (/^(href|src|action|formaction)$/i.test(name) && !isSafeAddress(value))) el.removeAttribute(name);
		}
		if (el.tagName === "A") Object.assign(el, {target: "_blank", rel: "noopener"});
		if (el.tagName === "IMG") el.loading = "lazy";
	}
	return root;
}

function toNodes (html) {
	const template = document.createElement("template"); // nothing in it runs or loads
	template.innerHTML = html;
	return clean(template.content);
}

/* ----- Damage in color ----- */

const TYPES = Object.values(DAMAGE_TYPES).join("|");
/** "8 fire" and the like, also in lists that end with "damage", and after "resistance to". Other uses of the words stay as they are. */
const DAMAGE = new RegExp(`(?:\\b\\d+ )?\\b(${TYPES})\\b(?=(?:,? (?:or |and )?(?:${TYPES})\\b)*,?(?: \\w+)? damage\\b)|(?<=\\b(?:resistance|resistant|immunity|immune|vulnerability|vulnerable) to )(${TYPES})\\b`, "gi");
const ANY_TYPE = new RegExp(`\\b(${TYPES})\\b`, "gi");

const damageSpan = (type, txt) => colored(h("span", {class: "damage"}, txt), "damage", type);

/** The damage type that dice are for: the first one after them in the sentence. */
function typeAfter (el) {
	for (let it = el.nextSibling; it; it = it.nextSibling) {
		if (it.nodeType === Node.ELEMENT_NODE) return it.matches(".damage") ? it.dataset.type : null;
		if (it.textContent.includes(".")) return null;
	}
	return null;
}

function colorDamage (root) {
	const texts = [];
	const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
	while (walker.nextNode()) if (!walker.currentNode.parentElement?.closest("a, .ve-roller")) texts.push(walker.currentNode);
	for (const node of texts) {
		const txt = node.textContent;
		const out = [];
		let at = 0;
		for (const it of txt.matchAll(/\b(?:damage types?|types? of damage)\b/i.test(txt) ? ANY_TYPE : DAMAGE)) {
			const type = (it[1] ?? it[2]).toLowerCase();
			const span = damageSpan(type, it[0]);
			span.dataset.type = type;
			out.push(txt.slice(at, it.index), span);
			at = it.index + it[0].length;
		}
		if (out.length) node.replaceWith(...out, txt.slice(at));
	}
	for (const el of root.querySelectorAll(".ve-roller")) {
		const type = typeAfter(el);
		if (type) colored(el, "damage", type);
		else if (/\bhit points\b/.test(el.parentElement?.textContent ?? "") && !/"subType":"(damage|d20)"/.test(el.dataset.packedDice)) el.classList.add("is-healing");
	}
	return root;
}

/** The text of an entry. */
export function toText (entries) {
	const el = h("div", {class: "text"});
	if (entries?.length) el.append(colorDamage(toNodes(Renderer.get().setFirstSection(true).render({type: "entries", entries}))));
	return el;
}

/** One line of a book, such as "{@item chain mail}", without its links. */
export const toPlain = txt => Renderer.stripTags(`${txt ?? ""}`);

export const bookName = source => Parser.sourceJsonToFull(source);
export const bookShort = source => Parser.sourceJsonToAbv(source);

/* ----- Facts ----- */

const SIZES = {T: "Tiny", S: "Small", M: "Medium", L: "Large", V: "Varies"};
const joined = list => sentence(list.filter(Boolean).map(it => toPlain(it.full ?? it.proficiency ?? it)).join(", "));
const damageOf = list => list ? plainOf(Parser.getFullImmRes(list)) : "";
const plainOf = html => toNodes(html).textContent.replace(/\s+/g, " ").trim();

const FACTS = {
	class: ent => [
		["Hit die", `d${ent.hd?.faces ?? 8}`],
		["Main abilities", requirementsOf(ent).map(group => group.map(([id]) => ABILITY_NAMES[id]).join(" or ")).join(" and ")],
		["Saving throws", (ent.proficiency ?? []).map(id => ABILITY_NAMES[id]).join(", ")],
		["Armor", joined(ent.startingProficiencies?.armor ?? []) || "None"],
		["Weapons", joined(ent.startingProficiencies?.weapons ?? []) || "None"],
	],
	race: ent => [
		["Size", (ent.size ?? []).map(it => SIZES[it] ?? it).join(" or ")],
		["Speed", Parser.getSpeedString(ent)],
		["Darkvision", ent.darkvision && `${ent.darkvision} ft.`],
		...(ent.foundryFlags?.faleria?.senses ?? []).flatMap(it => Object.entries(it)).map(([name, feet]) => [sentence(name), `${feet} ft.`]),
	],
	spell: ent => [
		["Casting time", plainOf(Parser.spTimeListToFull(ent.time ?? [], ent.meta))],
		["Range", plainOf(Parser.spRangeToFull(ent.range ?? {}))],
		["Components", plainOf(Parser.spComponentsToFull(ent.components ?? {}, ent.level))],
		["Duration", plainOf(Parser.spDurationToFull(ent.duration ?? []))],
	],
	monster: ent => [
		["Senses", joined([...ent.senses ?? [], ent.passive && `passive Perception ${ent.passive}`])],
		["Resistances", damageOf(ent.resist)],
		["Immunities", [damageOf(ent.immune), ent.conditionImmune && plainOf(Parser.getFullCondImm(ent.conditionImmune))].filter(Boolean).join("; ")],
		["Vulnerabilities", damageOf(ent.vulnerable)],
		["Languages", joined(ent.languages ?? [])],
		["Challenge", ent.cr && `${crOf(ent)}`],
	],
	item: ent => [
		["Damage", ent.dmg1 && `${ent.dmg1} ${damageTypesOf(ent).map(it => Parser.dmgTypeToFull(it)).join(" or ")}`],
		["Armor class", ent.ac && `${ent.ac}`],
		["Properties", (ent.property ?? []).map(it => Renderer.item.getProperty(it.uid ?? it, {isIgnoreMissing: true})?.name).filter(Boolean).join(", ")],
		["Range", ent.range && `${ent.range} ft.`],
		["Ammunition", ent.ammoType && sentence(ent.ammoType.split("|")[0])],
		["Weight", ent.weight && weightButton(ent.weight)],
		["Value", ent.value && Parser.itemValueToFull(ent)],
	],
};
/** [["Hit die", "d10"], ...] */
export const factsOf = (kind, ent) => (FACTS[kind]?.(ent) ?? []).filter(([, val]) => val);

export const schoolOf = spell => Parser.spSchoolAbvToFull(spell.school).toLowerCase();

export const speedOf = ent => plainOf(Parser.getSpeedString(ent));

const SUBTITLES = {
	monster: ent => plainOf(Renderer.monster.getTypeAlignmentPart(ent)),
	spell: ent => `${spellLevelName(ent.level)} · ${sentence(schoolOf(ent))}`,
	item: ent => {
		const {typeRarityHtml, subTypeHtml, tierHtml} = Renderer.item.getTypeRarityAndAttunementHtmlParts(ent);
		return sentence(plainOf([typeRarityHtml, subTypeHtml, tierHtml].filter(Boolean).join(", ")));
	},
};
export const subtitleOf = (kind, ent) => SUBTITLES[kind]?.(ent) ?? "";

/** What is shown of a creature next to the numbers from model/creatures.js. */
export const describeCreature = ent => ({kind: subtitleOf("monster", ent), picture: tokenOf(ent), speed: speedOf(ent), facts: factsOf("monster", ent)});

/* ----- Spells in short ----- */

const TIMES = {action: "Action", bonus: "Bonus action", reaction: "Reaction", minute: "min.", hour: "h"};
/** {time: "Bonus action", unit: "bonus", range: "60 ft.", isConcentration, isRitual} */
export function shortSpell (ent) {
	const [{number, unit} = {}] = ent.time ?? [];
	const {type, distance = {}} = ent.range ?? {};
	const feet = distance.amount ? `${distance.amount} ${distance.type === "miles" ? "mi." : "ft."}` : sentence(distance.type ?? type ?? "");
	return {
		unit,
		time: unit === "minute" || unit === "hour" ? `${number} ${TIMES[unit]}` : TIMES[unit] ?? sentence(unit ?? ""),
		range: type === "point" || !distance.amount ? feet : `${feet} ${type}`,
		isConcentration: !!ent.duration?.some(it => it.concentration),
		isRitual: !!ent.meta?.ritual,
	};
}

export const entriesOf = ent => ent._fullEntries ?? ent.entries ?? [];

/* ----- What links and pictures lead to ----- */

const PAGES = {spell: UrlUtil.PG_SPELLS, item: UrlUtil.PG_ITEMS, race: UrlUtil.PG_RACES, class: UrlUtil.PG_CLASSES, background: UrlUtil.PG_BACKGROUNDS, feat: UrlUtil.PG_FEATS, optionalfeature: UrlUtil.PG_OPT_FEATURES, aspiration: UrlUtil.PG_CHAR_CREATION_OPTIONS, monster: UrlUtil.PG_BESTIARY, action: UrlUtil.PG_ACTIONS};
/** The address of an entry on the site, or null if it has none. A character's copy of an item leads to the original, and a subclass opens on the page of its class. */
export function pageOf (kind, ent, {subclass = null} = {}) {
	if (kind === "subclass") return pageOf("class", {name: ent.className, source: ent.classSource}, {subclass: ent});
	const page = PAGES[kind];
	const [name, source] = "ref" in (ent ?? {}) ? ent.ref?.split("|") ?? [] : [ent?._versionBase_name ?? ent?.name, ent?._versionBase_source ?? ent?.source];
	if (!page || !source) return null;
	const state = subclass ? `${globalThis.HASH_PART_SEP}${UrlUtil.getClassesPageStatePart({subclass})}` : "";
	return `${page}#${UrlUtil.URL_TO_HASH_BUILDER[page]({...ent, name, source})}${state}`;
}

const KINDS = {"spells.html": "spell", "items.html": "item", "races.html": "race", "feats.html": "feat", "backgrounds.html": "background"};

/** What a link in a text leads to: {kind, ent, draw}. Entries without a text of their own, such as creatures, are drawn as the site does. */
export async function pFollow ({page, source, hash}) {
	const ent = await DataLoader.pCacheAndGet(page, source, hash);
	if (!ent) return null;
	if (ent.entries) return {kind: KINDS[page] ?? "", ent};
	const content = toBlock(page, ent);
	return content && {kind: "", ent, content};
}
function toBlock (page, ent) {
	const draw = Renderer.hover.getFnRenderCompact(page, {isStatic: true});
	if (!draw) return null;
	const table = h("table", {class: "is-block"}, [...toNodes(`<table>${draw(ent)}</table>`).firstChild.childNodes]);
	// That its book is switched off on the site doesn't matter for someone who chose it
	table.querySelector("a[href='blocklist.html']")?.closest("tr").remove();
	return h("div", {class: "text"}, table);
}
/** The whole of a creature, as the books print it. */
export const statBlock = ent => toBlock(UrlUtil.PG_BESTIARY, ent);
/** Where a link to a creature leads: see pFollow. */
export function linkToCreature (ref) {
	const [name, source] = ref.split("|");
	return {page: UrlUtil.PG_BESTIARY, source, hash: UrlUtil.URL_TO_HASH_BUILDER[UrlUtil.PG_BESTIARY]({name, source})};
}
/** The address of a creature's picture for the table, or null. The forms of one share it. */
export function tokenOf (ent) {
	const own = ent._versionBase_isVersion && !Renderer.monster.hasToken(ent) ? {name: ent._versionBase_name, source: ent._versionBase_source, hasToken: ent._versionBase_hasToken} : ent;
	return Renderer.monster.hasToken(own) ? Renderer.monster.getTokenUrl(own) : null;
}

/** Whether an address is one of the site's own pictures, or of the official ones that it shows. */
export function isOurPicture (txt) {
	try {
		const {href} = new URL(txt, document.baseURI);
		return [document.baseURI, globalThis.DEPLOYED_IMG_ROOT].some(it => it && href.startsWith(it));
	} catch {
		return false;
	}
}

/** The address of an entry's first picture, or null. */
export async function pGetPicture (kind, ent) {
	if (!ent.fluff && !ent.hasFluff && !ent.hasFluffImages) return null;
	const fluff = await Renderer[kind]?.pGetFluff?.(ent);
	const [image] = fluff?.images ?? [];
	return image ? Renderer.utils.getEntryMediaUrl(image, "href", "img") : null;
}
