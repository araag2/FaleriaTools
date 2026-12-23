import {h, icon, menuButton, pAsk, pTell, toast} from "../tools/shared/dom.js";
import {glyph, portrait, segments} from "./view.js";
import {deviceNote} from "./install.js";
import {newCharacter} from "./model/character.js";
import {newEncounter} from "./model/encounter/encounter.js";
import {showGuide} from "./guide.js";
import {themeButton} from "../tools/shared/theme.js";

/** The first screen: the characters or the encounters on this device. */

const DAY = 24 * 60 * 60 * 1000;
function ago (time) {
	const days = Math.floor((new Date().setHours(0, 0, 0, 0) - new Date(time).setHours(0, 0, 0, 0)) / DAY);
	return days <= 0 ? "today" : days === 1 ? "yesterday" : days < 30 ? `${days} days ago` : new Date(time).toLocaleDateString();
}

/** `address` gives the parts of a file's address, and `make` those of a new one. */
const KINDS = {
	character: {
		title: "Your characters",
		about: () => ["They are saved on this device. Export one to keep a copy, or to move it to another device. ", h("button", {type: "button", class: "text-button", onclick: showGuide}, "How it works")],
		one: "character",
		none: "No characters yet.",
		first: "Create your first character",
		drawFace: ({details, name}) => portrait(details.picture, name),
		address: id => [id],
		make: () => [newCharacter().id, "create"],
		menu: (id, go) => [["Edit choices", () => go(id, "create")]],
	},
	encounter: {
		title: "Your encounters",
		about: () => "For the DM: prepare fights, and run them. They are saved on this device. Export one to keep a copy, or to move it to another device.",
		one: "encounter",
		none: "No encounters yet.",
		first: "Prepare your first encounter",
		drawFace: () => h("span", {class: "portrait"}, glyph("swords")),
		address: id => ["encounter", id],
		make: () => ["encounter", newEncounter().id, "new"],
		menu: () => [],
	},
};

export async function pShowList (root, {kind, stores, go}) {
	const store = stores[kind];
	const {title, about, one, none, first, drawFace, address, make, menu} = KINDS[kind];
	const records = await store.pList();
	const again = () => pShowList(root, {kind, stores, go});
	const open = id => go(...address(id));

	const card = record => {
		const {[kind]: file, title: line, changed, exported} = record;
		const {id} = file;
		const shown = file.name || `Unnamed ${one}`;
		return h("article", {class: "character"},
			h("button", {type: "button", class: "character-main", onclick: () => open(id)},
				drawFace(file),
				h("span", {}, h("strong", {}, shown), h("span", {}, line), h("small", {class: "hint"}, `Changed ${ago(changed)} · ${exported ? `Exported ${ago(exported)}` : "Never exported"}`)),
			),
			menuButton(icon("more"), () => [
				...menu(id, go),
				["Export as a file", async () => { await store.pExport(id); again(); }],
				["Duplicate", async () => {
					await store.pPut({...record, [kind]: {...structuredClone(file), id: crypto.randomUUID(), name: `${shown} (copy)`}, changed: Date.now(), exported: null});
					again();
				}],
				null,
				["Delete", async () => {
					await store.pDelete(id);
					await again();
					toast(`${shown} was deleted.`, ["Undo", async () => { await store.pPut(record); again(); }]);
				}, {isDanger: true}],
			], {class: "icon-button", title: "More", ariaLabel: `More for ${shown}`}),
		);
	};

	const input = h("input", {type: "file", accept: ".json,application/json", hidden: true});
	input.onchange = async () => {
		try {
			const file = await store.pReadFile(input.files[0]);
			const known = await store.pGet(file.id);
			const answer = known ? await pAsk({title: `You already have this ${one}`, text: `Replace "${known[kind].name || `Unnamed ${one}`}" with the one from the file, or keep both?`, buttons: [["", "Cancel"], ["both", "Keep both"], ["replace", "Replace", "main"]]}) : "new";
			if (!answer) return;
			if (answer === "both") file.id = crypto.randomUUID();
			await store.pPut({[kind]: file, title: known?.title ?? "", changed: Date.now(), exported: Date.now()});
			open(file.id);
		} catch (e) {
			await pTell("This file can't be opened", e.message);
		} finally {
			input.value = "";
		}
	};

	const create = () => go(...make());
	root.replaceChildren(h("main", {class: "home"},
		h("nav", {class: "home-kinds"}, segments([["character", "Characters"], ["encounter", "Encounters"]], kind, to => go(to === "encounter" && "encounters"))),
		h("header", {class: "home-head"},
			h("div", {}, h("h1", {}, title), h("p", {class: "hint"}, about())),
			h("div", {class: "buttons"},
				themeButton(),
				h("button", {type: "button", class: "button", onclick: () => input.click()}, "Import"),
				!!records.length && h("button", {type: "button", class: "button main", onclick: create}, icon("add"), `New ${one}`),
			),
			input,
		),
		records.length
			? h("div", {class: "characters"}, records.map(card))
			: h("div", {class: "home-empty"}, h("p", {}, none), h("button", {type: "button", class: "button main", onclick: create}, icon("add"), first)),
		deviceNote(),
	));
}
