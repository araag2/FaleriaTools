import {bookName, entriesOf, factsOf, pFollow, pGetPicture, pageOf, subtitleOf, toText} from "./texts.js";
import {CONDITIONS} from "./model/rules.js";
import {describeAmount} from "./model/bonuses.js";
import {factList, linkButton, partList, readWhole, redraw, signed} from "./view.js";
import {h, iconButton, labelled, logError, toast} from "../tools/shared/dom.js";
import {makeCover} from "./back.js";

/**
 * The panel with the details of something: beside the page on a computer, and from below on a phone.
 * Links in a text open in the same panel, with a way back.
 */

/** What is open, the last one on top: {title, subtitle, href, isWide, content, draw}, and `cover` for the Back of a phone. */
let trail = [];
let dialog = null;

const valueOf = it => typeof it === "function" ? it() : it;

function draw ({isAgain = false} = {}) {
	const {title, subtitle, href, isWide, content, draw: drawContent} = trail.at(-1);
	const body = drawContent ? drawContent() : content;
	if (!body) return goBack(); // what it was about is gone
	if (!dialog) {
		const el = dialog = h("dialog", {class: "panel"}, h("div", {class: "panel-in"}));
		el.onclose = () => { if (dialog === el) closeDetails(); }; // Esc; another one may be open by the time this comes
		el.onclick = evt => { if (evt.target === el) closeDetails(); }; // next to it
		document.body.append(dialog);
		dialog.showModal();
	}
	const {scrollTop} = dialog;
	dialog.classList.toggle("is-wide", !!isWide);
	redraw(dialog.firstChild,
		h("header", {},
			trail.length > 1 && iconButton("back", "Back", goBack),
			h("div", {class: "panel-title"}, h("h2", {}, valueOf(title)), subtitle && h("p", {class: "hint"}, valueOf(subtitle))),
			linkButton(href),
			iconButton("close", "Close", closeDetails),
		),
		h("div", {class: "panel-body"}, body),
	);
	dialog.scrollTop = isAgain ? scrollTop : 0;
}

/** Close the panel, with everything that was opened in it. */
export function closeDetails () {
	const was = {dialog, trail};
	dialog = null;
	trail = [];
	was.dialog?.close();
	was.dialog?.remove();
	for (const {cover} of was.trail) cover(false);
}

export function goBack () {
	trail.pop()?.cover(false);
	if (trail.length) draw();
	else closeDetails();
}

/**
 * Show something in the panel: `content` are elements. What can change while it is open has a function `draw` instead,
 * which gives the elements again after each change, or null once there is nothing left to show.
 */
export function showDetails (page) {
	const cover = makeCover(() => goBack());
	trail.push({...page, cover});
	cover(true);
	draw();
}

/** After a change of the character. While the user types, the panel stays as it is. */
export function refreshDetails ({isTyping}) {
	if (dialog && !isTyping && trail.at(-1).draw) draw({isAgain: true});
}

/** The text of an entry, with its facts. `content` can take the place of the text itself. */
export const entryText = (kind, ent, {content = null} = {}) => [factList(factsOf(kind, ent)), content ?? toText(entriesOf(ent)), !!ent.entriesHigherLevel && toText(ent.entriesHigherLevel)];
/** The same with its picture. */
export function entryDetails (kind, ent, {content = null} = {}) {
	const picture = h("div", {class: "panel-picture", hidden: true});
	if (kind) {
		pGetPicture(kind, ent).then(url => {
			if (!url) return;
			picture.append(h("img", {src: url, alt: "", onload: () => { picture.hidden = false; }}));
		}).catch(logError);
	}
	return [entryText(kind, ent, {content}), picture];
}
export const entrySubtitle = (kind, ent) => [subtitleOf(kind, ent), ent.source && bookName(ent.source)].filter(Boolean).join(" · ");

/** Show an entry of the books, or one like it. `kind` is as in books.js. */
export const showEntry = (kind, ent, {before = null, content = null} = {}) => showDetails({
	title: ent.name,
	subtitle: entrySubtitle(kind, ent),
	href: pageOf(kind, ent),
	content: [before, entryDetails(kind, ent, {content})],
});

/**
 * Show where a number comes from. `get(sheet)` gives its total, and `key` is its name in the character's changes, with which the player can set it.
 * `isPlain` is for one that isn't added to a roll, such as armor class. `more(sheet)` gives what else to show. Without a total, there is nothing to show any more.
 */
export function showNumber (session, title, get, {isPlain = false, key = null, more = () => null} = {}) {
	const format = val => isPlain ? `${val}` : signed(val);
	const setTo = value => session.change(({changes}) => {
		if (value === null) delete changes[`number/${key}`];
		else changes[`number/${key}`] = {value};
	});
	showDetails({
		title,
		draw: () => {
			const total = get(session.sheet);
			if (!total) return null;
			const isSet = !!session.character.changes[`number/${key}`];
			const input = h("input", {type: "text", inputMode: "numeric", placeholder: `${total.value}`, onchange: () => { if (readWhole(input.value) !== null) setTo(readWhole(input.value)); }});
			return [
				h("div", {class: "number-total"}, format(total.value)),
				partList([
					...total.parts.map(([from, val], i) => [from, isPlain && !i ? `${val}` : signed(val)]),
					...total.dice.map(([from, dice]) => [from, describeAmount({dice})]),
					...total.modes,
				]),
				more(session.sheet),
				!!key && h("div", {class: "set-by-hand"},
					labelled("Set it by hand", input),
					isSet && h("button", {type: "button", class: "button", onclick: () => setTo(null)}, "Work it out again"),
				),
			];
		},
	});
}

/** Show what a link of the books leads to. */
export async function pShowLink ({page, source, hash}) {
	try {
		const found = await pFollow({page, source, hash});
		if (found) showEntry(found.kind, found.ent, {content: found.content});
		else toast("This entry isn't in the books.");
	} catch (e) {
		toast("This entry couldn't be loaded.");
		logError(e);
	}
}

export function showCondition (books, name) {
	const own = !CONDITIONS.includes(name) && books.ownCondition(name);
	if (own) showEntry("", own);
	else pShowLink({page: "conditionsdiseases.html", source: "PHB", hash: `${name}_phb`});
}

/** Open what the links in texts lead to. */
export function followLinks () {
	document.addEventListener("click", evt => {
		const link = evt.target.closest?.("[data-vet-page]");
		if (!link) return;
		evt.preventDefault();
		const {vetPage: page, vetSource: source, vetHash: hash} = link.dataset;
		pShowLink({page, source, hash});
	});
}
