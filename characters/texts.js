import {h} from "../tools/shared/dom.js";
import {ABILITY_NAMES, requirementsOf, sentence} from "./model/rules.js";

/** The texts of the books as elements, and short facts about entries. Only this file and books.js use the site's own code. */

const {DataLoader, Parser, Renderer} = globalThis;

const FORBIDDEN = "script, style, link, meta, base, iframe, object, embed, form, .ve-rd__h-toggle";
/** Leave out everything that does something by itself: a character can come from someone else, and links open here instead of on the site. */
function clean (root) {
	root.querySelectorAll(FORBIDDEN).forEach(it => it.remove());
	for (const el of root.querySelectorAll("*")) {
		for (const {name, value} of [...el.attributes]) {
			if (/^on/i.test(name) || name === "title" || (/^(href|src|action|formaction|xlink:href)$/i.test(name) && /^\s*(javascript|data:text)/i.test(value))) el.removeAttribute(name);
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

/** The text of an entry. */
export function toText (entries) {
	const el = h("div", {class: "text"});
	if (entries?.length) el.append(toNodes(Renderer.get().setFirstSection(true).render({type: "entries", entries})));
	return el;
}

/** One line of a book, such as "{@item chain mail}", without its links. */
export const toPlain = txt => Renderer.stripTags(`${txt ?? ""}`);

export const bookName = source => Parser.sourceJsonToFull(source);
export const bookShort = source => Parser.sourceJsonToAbv(source);

/* ----- Facts ----- */

const SIZES = {T: "Tiny", S: "Small", M: "Medium", L: "Large", V: "Varies"};
const joined = list => sentence(list.filter(Boolean).map(it => toPlain(it.full ?? it.proficiency ?? it)).join(", "));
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
	],
	spell: ent => [
		["Casting time", plainOf(Parser.spTimeListToFull(ent.time ?? [], ent.meta))],
		["Range", plainOf(Parser.spRangeToFull(ent.range ?? {}))],
		["Components", plainOf(Parser.spComponentsToFull(ent.components ?? {}, ent.level))],
		["Duration", plainOf(Parser.spDurationToFull(ent.duration ?? []))],
	],
	item: ent => [
		["Damage", ent.dmg1 && `${ent.dmg1} ${Parser.dmgTypeToFull(ent.dmgType) ?? ""}`],
		["Armor class", ent.ac && `${ent.ac}`],
		["Properties", (ent.property ?? []).map(it => Renderer.item.getProperty(it.uid ?? it, {isIgnoreMissing: true})?.name).filter(Boolean).join(", ")],
		["Range", ent.range && `${ent.range} ft.`],
		["Weight", ent.weight && `${ent.weight} lb.`],
		["Value", ent.value && Parser.itemValueToFull(ent)],
	],
};
/** [["Hit die", "d10"], ...] */
export const factsOf = (kind, ent) => (FACTS[kind]?.(ent) ?? []).filter(([, val]) => val);

export const schoolOf = spell => Parser.spSchoolAbvToFull(spell.school).toLowerCase();
const ORDINALS = ["Cantrip", "1st level", "2nd level", "3rd level"];
export const spellLevelName = level => ORDINALS[level] ?? `${level}th level`;

const SUBTITLES = {
	spell: ent => `${spellLevelName(ent.level)} · ${sentence(schoolOf(ent))}`,
	item: ent => {
		const {typeRarityHtml, subTypeHtml, tierHtml} = Renderer.item.getTypeRarityAndAttunementHtmlParts(ent);
		return sentence(plainOf([typeRarityHtml, subTypeHtml, tierHtml].filter(Boolean).join(", ")));
	},
};
export const subtitleOf = (kind, ent) => SUBTITLES[kind]?.(ent) ?? "";

export const entriesOf = ent => ent._fullEntries ?? ent.entries ?? [];

/* ----- What links and pictures lead to ----- */

const KINDS = {"spells.html": "spell", "items.html": "item", "races.html": "race", "feats.html": "feat", "backgrounds.html": "background"};

/** What a link in a text leads to: {kind, ent, draw}. Entries without a text of their own, such as creatures, are drawn as the site does. */
export async function pFollow ({page, source, hash}) {
	const ent = await DataLoader.pCacheAndGet(page, source, hash);
	if (!ent) return null;
	if (ent.entries) return {kind: KINDS[page] ?? "", ent};
	const draw = Renderer.hover.getFnRenderCompact(page, {isStatic: true});
	return draw ? {kind: "", ent, content: h("div", {class: "text"}, h("table", {class: "is-block"}, toNodes(`<table>${draw(ent)}</table>`).firstChild.childNodes))} : null;
}

/** The address of an entry's first picture, or null. */
export async function pGetPicture (kind, ent) {
	if (!ent.fluff && !ent.hasFluff && !ent.hasFluffImages) return null;
	const fluff = await Renderer[kind]?.pGetFluff?.(ent);
	const [image] = fluff?.images ?? [];
	return image ? Renderer.utils.getEntryMediaUrl(image, "href", "img") : null;
}
