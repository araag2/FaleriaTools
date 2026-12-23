import {h, iconButton, logError, toast} from "../tools/shared/dom.js";
import {bookName, entriesOf, factsOf, pFollow, pGetPicture, subtitleOf, toText} from "./texts.js";
import {factList, signed} from "./view.js";

/**
 * The panel with the details of something: beside the page on a computer, and from below on a phone.
 * Links in a text open in the same panel, with a way back.
 */

let trail = [];
let dialog = null;

function draw () {
	const {title, subtitle, content} = trail.at(-1);
	if (!dialog) {
		dialog = h("dialog", {class: "panel"});
		dialog.onclose = () => { dialog.remove(); dialog = null; trail = []; };
		dialog.onclick = evt => { if (evt.target === dialog) dialog.close(); }; // next to it
		document.body.append(dialog);
		dialog.showModal();
	}
	dialog.replaceChildren(h("div", {class: "panel-in"},
		h("header", {},
			trail.length > 1 && iconButton("back", "Back", () => { trail.pop(); draw(); }),
			h("div", {class: "panel-title"}, h("h2", {}, title), subtitle && h("p", {class: "hint"}, subtitle)),
			iconButton("close", "Close", () => dialog.close()),
		),
		content,
	));
	dialog.scrollTop = 0;
}

/** Show something in the panel: `content` are elements. */
export function showDetails ({title, subtitle = "", content}) {
	trail.push({title, subtitle, content: h("div", {class: "panel-body"}, content)});
	draw();
}

/** Show an entry of the books, or one like it. `kind` is as in books.js. */
export function showEntry (kind, ent, {title = ent.name, subtitle = null, before = null, content = null} = {}) {
	const picture = h("div", {class: "panel-picture", hidden: true});
	if (kind) {
		pGetPicture(kind, ent).then(url => {
			if (!url) return;
			picture.append(h("img", {src: url, alt: "", onload: () => { picture.hidden = false; }}));
		}).catch(logError);
	}
	showDetails({
		title,
		subtitle: subtitle ?? [subtitleOf(kind, ent), ent.source && bookName(ent.source)].filter(Boolean).join(" · "),
		content: [before, factList(factsOf(kind, ent)), content ?? toText(entriesOf(ent)), ent.entriesHigherLevel && toText(ent.entriesHigherLevel), picture],
	});
}

/** Show where a number comes from. `isPlain` is for one that isn't added to a roll, such as armor class. */
export function showNumber (title, total, {isPlain = false, more = null} = {}) {
	const format = val => isPlain ? `${val}` : signed(val);
	showDetails({
		title,
		content: [
			h("div", {class: "number-total"}, format(total.value)),
			h("ul", {class: "number-parts"}, total.parts.map(([from, val], i) => h("li", {}, h("span", {}, from), h("b", {}, isPlain && !i ? `${val}` : signed(val))))),
			more,
		],
	});
}

/** Open what the links in texts lead to. */
export function followLinks () {
	document.addEventListener("click", async evt => {
		const link = evt.target.closest?.("[data-vet-page]");
		if (!link) return;
		evt.preventDefault();
		const {vetPage: page, vetSource: source, vetHash: hash} = link.dataset;
		try {
			const found = await pFollow({page, source, hash});
			if (found) showEntry(found.kind, found.ent, {content: found.content});
			else toast("This entry isn't in the books.");
		} catch (e) {
			toast("This entry couldn't be loaded.");
			logError(e);
		}
	});
}
