import {ago, drawHome, drawNone, importButton} from "../files.js";
import {fill, glyph, keepPlace, makeRows, redraw, searchInput} from "../view.js";
import {h, icon, menuButton, pAskText} from "../../tools/shared/dom.js";
import {isInFolder, nameOfFolder, parentOf} from "../model/encounter/library.js";
import {KIND, Library, nameOf} from "./library.js";
import {layout, phone, setLayout} from "./layout.js";
import {menuOf, drawPreview, drawTag, pAskFolder, pDo, pMoveTo} from "./preview.js";
import {refreshDetails, showDetails} from "../details.js";
import {makeDraggable} from "../drag.js";
import {showEncounterGuide} from "./guide.js";
import {newEncounter} from "../model/encounter/encounter.js";
import {paint} from "../looks.js";

/** The encounters on this device: folders on the left, what is in the open one, and a preview on the right. A phone shows the preview in a panel. */

let library = null;

const FOLDER = "folder/";

/* ----- Folders ----- */

function drawFolder ({path, name, depth, count}) {
	const open = () => {
		setLayout({folder: path});
		library.ui.isFoldersOpen = false;
		library.onChange({isTyping: false});
	};
	const isReal = !!path;
	const el = h("li", {"class": "folder", "style": `--depth: ${depth}`, "data-drop": path === "" ? null : `${FOLDER}${path ?? ""}`},
		h("button", {"type": "button", "class": "folder-main", "ariaCurrent": layout.folder === path ? "true" : null, "data-key": `folder/${path}`, "onclick": open},
			glyph(path === "" ? "layer-group" : path === null ? "inbox" : layout.folder === path ? "folder-open" : "folder"), h("span", {}, name), h("small", {}, count)),
		isReal && menuButton(icon("more"), () => [
			["New folder in it", () => pAskFolder(library, path)],
			["Rename", async () => {
				const typed = await pAskText({title: "Rename the folder", label: "Name", value: name, yes: "Rename"});
				if (typed && typed !== name) library.pRenameFolder(path, typed);
			}],
			null,
			["Delete the folder", () => pDo(library.pDeleteFolder(path), count ? `“${name}” is gone. What was in it is ${parentOf(path) ? `in “${nameOfFolder(parentOf(path))}”` : "in no folder"}.` : `“${name}” is gone.`), {isDanger: true}],
		], {"class": "icon-button", "title": "More", "ariaLabel": `More for ${name}`, "data-key": `folder/${path}/more`}),
	);
	if (!isReal) return el;
	return makeDraggable(el, {
		getGhost: () => name,
		canDrop: to => to.startsWith(FOLDER) && !isInFolder(to.slice(FOLDER.length), path) && to.slice(FOLDER.length) !== parentOf(path),
		drop: to => pDo(library.pMoveFolder(path, to.slice(FOLDER.length)), `“${name}” is ${to === FOLDER ? "in no other folder" : `in “${nameOfFolder(to)}”`}.`),
	});
}

function drawFolders () {
	const {folders, encounters} = library;
	const all = [
		{path: "", name: "All encounters", depth: 0, count: encounters.length},
		...folders,
		...folders.length ? [{path: null, name: "In no folder", depth: 0, count: encounters.filter(it => !it.folder).length}] : [],
	];
	return [
		h("button", {"type": "button", "class": "folder-now", "ariaExpanded": `${!!library.ui.isFoldersOpen}`, "data-key": "folders", "onclick": () => { library.ui.isFoldersOpen = !library.ui.isFoldersOpen; library.onChange({isTyping: false}); }}, glyph("folder-open"), all.find(it => it.path === layout.folder)?.name, icon("down")),
		h("ul", {class: `folders ${library.ui.isFoldersOpen ? "is-unfolded" : ""}`}, all.map(it => drawFolder(it)),
			h("li", {}, h("button", {"type": "button", "class": "text-button", "data-key": "folder-add", "onclick": () => pAskFolder(library)}, icon("add"), "New folder")),
		),
	];
}

/* ----- The list ----- */

/** All that a row shows. */
const lookAt = (record, isShown) => {
	const {encounter: {id, folder, tags}, title, changed} = record;
	return {id, folder, tags, title, isShown, name: nameOf(record), when: ago(changed), isElsewhere: !!folder && folder !== layout.folder};
};
function drawRow (go, {id, folder, tags, title, isShown, name, when, isElsewhere}) {
	const open = () => {
		if (library.ui.selected === id && isShown) return go("encounter", id);
		library.ui.selected = id;
		library.onChange({isTyping: false});
		if (phone.matches) showPanel(id, go);
	};
	const el = h("li", {class: `shelf-row ${isShown ? "is-shown" : ""}`},
		h("button", {"type": "button", "class": "shelf-main", "title": isShown ? "Click once more to open it" : null, "ariaCurrent": isShown ? "true" : null, "data-key": `row/${id}`, "onclick": open},
			paint(h("span", {class: "portrait"}, glyph("swords")), tags[0]?.color ?? ""),
			h("span", {class: "shelf-text"},
				h("strong", {}, name),
				h("span", {class: "shelf-line"}, title),
				(tags.length > 0 || isElsewhere) && h("span", {class: "effects"}, tags.map(it => drawTag(it)), isElsewhere && h("small", {class: "hint"}, glyph("folder"), folder.replaceAll("/", " / "))),
			),
			h("small", {class: "hint"}, when),
		),
		menuButton(icon("more"), () => menuOf(library, library.get(id), go), {"class": "icon-button", "title": "More", "ariaLabel": `More for ${name}`, "data-key": `row/${id}/more`}),
	);
	return makeDraggable(el, {
		getGhost: () => name,
		canDrop: to => to.startsWith(FOLDER) && to.slice(FOLDER.length) !== folder,
		drop: to => pMoveTo(library, id, to.slice(FOLDER.length)),
	});
}

/** `rows` is the list itself, which is brought up to date and not drawn again. */
function drawShelf (rows, found) {
	const {ui, tags} = library;
	const again = () => library.onChange({isTyping: false});
	const toggle = name => {
		ui.tags = ui.tags.includes(name) ? ui.tags.filter(it => it !== name) : [...ui.tags, name];
		again();
	};
	const isSearching = !!ui.search || ui.tags.length > 0;
	return [
		h("div", {class: "shelf-head"},
			searchInput("Name, monster or tag", ui.search, txt => { ui.search = txt; again(); }, {"data-key": "shelf/search"}),
			h("select", {"ariaLabel": "Order", "title": "Order", "data-key": "shelf/sort", "onchange": evt => { setLayout({sort: evt.target.value}); again(); }}, [["changed", "Last used"], ["name", "By name"]].map(([value, label]) => h("option", {value, selected: value === layout.sort}, label))),
		),
		tags.length > 0 && h("div", {class: "effects shelf-tags"}, tags.map(({name, color, count}) => paint(h("button", {"type": "button", "class": "effect is-tag", "ariaPressed": `${ui.tags.includes(name)}`, "title": `Only those with the tag “${name}”`, "data-key": `filter/${name}`, "onclick": () => toggle(name)}, name, h("small", {}, count)), color))),
		found.length
			? rows
			: h("div", {class: "shelf-none"},
				h("p", {}, isSearching ? "Nothing was found here." : "This folder is empty. Move encounters here, or make a new one."),
				isSearching && h("button", {type: "button", class: "text-button", onclick: () => { Object.assign(ui, {search: "", tags: []}); again(); }}, "Show all"),
			),
		library.unread > 0 && h("p", {class: "warning"}, `${library.unread} can't be shown, as a newer version of the app saved ${library.unread === 1 ? "it" : "them"}. Reload the app to update it.`),
	];
}

/* ----- The page ----- */

function showPanel (id, go) {
	const get = () => library.get(id);
	showDetails({
		title: () => nameOf(get()),
		subtitle: () => get().title,
		draw: () => get() && h("div", {class: "preview is-panel"}, drawPreview(library, get(), go, {isPanel: true})),
	});
}

export async function pShowEncounters (root, {stores, books, pBooks, go: goTo}) {
	setLayout({}); // from now on, the page with the characters leads here too: see isForDm
	library ??= new Library({stores, books, pBooks});
	await library.pRefresh();
	const go = (...parts) => {
		if (document.querySelector("dialog[open]")) document.querySelector("dialog[open]").close();
		goTo(...parts);
	};

	const folders = h("nav", {class: "folders-pane", ariaLabel: "Folders"});
	const shelf = h("section", {class: "shelf"});
	const rows = h("ul", {class: "shelf-rows"});
	const drawRows = makeRows(rows, it => drawRow(go, it));
	const preview = h("aside", {class: "preview", ariaLabel: "Preview"});
	const buttons = h("div", {class: "buttons"});
	const content = h("div", {class: "library"});
	const page = drawHome({
		kind: "encounter",
		title: "Your encounters",
		about: ["For the DM: prepare fights, and run them. They are saved on this device. ", h("button", {type: "button", class: "text-button", onclick: showEncounterGuide}, "How it works")],
		buttons,
		content,
		go,
	});
	page.classList.add("is-library");

	const create = label => h("button", {type: "button", class: "button main", onclick: () => go("encounter", newEncounter().id, "new")}, icon("add"), label);
	const importing = importButton(library.store, KIND, async added => {
		await library.pRefresh();
		library.pAdd(added.map(it => library.get(it.encounter.id)));
	});

	/** While a name is typed, its input stays as it is. */
	const draw = ({isTyping = false} = {}) => {
		if (!page.isConnected) return;
		const isNew = !library.records.length && !library.unread;
		redraw(buttons, importing, !isNew && create("New encounter"));
		if (isNew) return content.replaceChildren(drawNone("No encounters yet.", create("Prepare your first encounter")));
		if (!folders.isConnected) content.replaceChildren(folders, shelf, preview);
		const {found} = library;
		const shown = found.find(it => it.encounter.id === library.ui.selected) ?? found[0];
		redraw(folders, drawFolders());
		keepPlace(shelf, () => {
			drawRows(found.map(it => lookAt(it, it === shown && !phone.matches)));
			fill(shelf, drawShelf(rows, found));
		});
		if (!isTyping) redraw(preview, shown && !phone.matches ? drawPreview(library, shown, go) : null);
		refreshDetails({isTyping});
	};
	library.onChange = draw;
	root.replaceChildren(page);
	draw();
	const controller = new AbortController();
	phone.addEventListener("change", () => page.isConnected ? draw() : controller.abort(), {signal: controller.signal});
}
