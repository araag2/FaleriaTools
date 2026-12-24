import {addParty, isHurt, memberOf, newMember, newParty, rested, setMember} from "../model/encounter/party.js";
import {build} from "../model/build.js";
import {glyph} from "../view.js";
import {readCharacter} from "../model/character.js";
import {goBack, showDetails} from "../details.js";
import {h, icon, iconButton, menuButton, pTell, toast} from "../../tools/shared/dom.js";
import {Session} from "../session.js";

/** The party: the players' characters, with the numbers that the DM needs. It is saved once, for all encounters. */

const titleOf = ({members}) => members.map(it => it.name).filter(Boolean).join(", ");
class PartySession extends Session {
	work (party) { return {title: titleOf(party)}; }
}
/** Another state of the party of this encounter. */
export function saveParty (session, party) {
	session.party = party;
	session.parties.save(party, titleOf(party));
	session.refresh();
}

/** The one of this encounter, or the one that was used last. */
const pFindParty = async ({party, parties}) => party ?? (await parties.pList())[0]?.party ?? null;

const isHere = ({encounter}, {members}) => members.every(({id}) => encounter.fighters.some(it => it.hero === id));

function join (session, party) {
	session.party = party;
	session.change(it => addParty(it, party));
	const {length} = party.members;
	session.offerUndo(`${length} character${length === 1 ? " is" : "s are"} here.`, ["Edit", () => showParty(session)]);
}

/** Add it with one click, once there is one. */
export async function pAddParty (session) {
	const party = await pFindParty(session);
	if (!party?.members.length || isHere(session, party)) return showParty(session);
	join(session, party);
}

/** [key, label, title, isNumber] */
const FIELDS = [["name", "Name"], ["ac", "AC", "Armor class", true], ["hp", "HP", "Hit points", true], ["initiative", "Init.", "Initiative bonus", true], ["passive", "Perc.", "Passive Perception", true], ["level", "Level", "Level", true]];

export async function showParty (session) {
	const known = await pFindParty(session);
	const party = new PartySession(known ?? {...newParty(), members: [newMember()]}, {
		store: session.parties,
		onChange: how => {
			// The encounter has their numbers from here
			if (session.party) Object.assign(session, {party: party.file});
			session.refresh();
			session.onChange(how);
		},
	});
	const add = () => {
		party.change(it => { it.members.push(newMember()); });
		document.querySelector(".party li:last-of-type input")?.focus();
	};
	/** Characters with all their numbers: those on this device, or from the files that players send. */
	const pAddCharacters = async characters => {
		await session.books.pLoad("item", "spell");
		const members = characters.map(it => memberOf(it, build(it, session.books)));
		party.change(it => { for (const member of members) setMember(it, member); });
		toast(`${members.map(it => it.name).join(", ")}: the numbers are in.`, ["Undo", () => party.undo()]);
	};
	const files = h("input", {type: "file", accept: ".json,application/json", multiple: true, hidden: true});
	files.onchange = async () => {
		const read = [];
		for (const file of files.files) await session.characters.pReadFile(file).then(it => read.push(it)).catch(e => pTell(`“${file.name}” can't be opened`, e.message));
		files.value = "";
		if (read.length) await pAddCharacters(read);
	};
	const records = await session.characters.pList();
	const listCharacters = () => [
		["From a file of a player...", () => files.click()],
		records.length > 0 && null,
		...records.map(({character, title}) => [h("span", {class: "menu-two"}, character.name || "Unnamed character", !!title && h("small", {}, title)), () => pAddCharacters([readCharacter(character)])]),
	];
	const drawWounds = ({members}) => h("p", {class: "party-wounds"},
		glyph("droplet"),
		h("span", {}, `Hurt from the last fight: ${members.filter(it => it.damage > 0).map(it => `${it.name} ${Math.max(0, it.hp - it.damage)} / ${it.hp}`).join(", ")}`),
		h("button", {"type": "button",
			"class": "button",
			"data-key": "party/rest",
			"title": "Everyone has all hit points again",
			"onclick": () => {
				party.change(it => { it.members = rested(it).members; });
				if (!session.encounter.combat && session.table.fighters.some(it => it.hero && it.damage)) session.change(it => { for (const one of it.fighters) if (one.hero) one.damage = 0; });
			}}, "Long rest"),
	);
	const drawMember = member => h("li", {},
		FIELDS.map(([key, label, title = label, isNumber = false]) => h("input", {
			"type": "text",
			"class": `is-${key}`,
			"value": member[key],
			title,
			"ariaLabel": title,
			"placeholder": label,
			"inputMode": isNumber ? "numeric" : "text",
			"data-key": `party/${member.id}/${key}`,
			"onfocus": evt => { if (isNumber) evt.target.select(); },
			"oninput": evt => {
				const {value} = evt.target;
				if (isNumber && !/^\s*[+-]?\d{1,3}\s*$/.test(value)) return;
				party.change(it => { it.members.find(({id}) => id === member.id)[key] = isNumber ? Number(value) : value; }, {key: `party/${member.id}/${key}`});
			},
			"onkeydown": evt => { if (evt.key === "Enter" && member === party.file.members.at(-1)) add(); },
		})),
		iconButton("remove", `Remove ${member.name || "this one"}`, () => {
			party.change(it => { it.members = it.members.filter(({id}) => id !== member.id); });
			toast(`${member.name || "The character"} left the party.`, ["Undo", () => party.undo()]);
		}),
	);
	showDetails({
		title: "Your party",
		subtitle: "What you need to know of your players’ characters, for all your encounters.",
		isWide: true,
		draw: () => {
			const {file} = party;
			const canAdd = file.members.length > 0 && !isHere(session, file);
			return [
				h("div", {class: "party"},
					h("div", {class: "party-labels", ariaHidden: "true"}, FIELDS.map(([, label, title = label]) => h("span", {title}, label))),
					h("ul", {}, file.members.map(drawMember)),
				),
				!session.encounter.combat && isHurt(file) && drawWounds(file),
				h("div", {class: "party-foot"},
					h("div", {},
						h("button", {"type": "button", "class": "text-button", "data-key": "party/add", "onclick": add}, icon("add"), "Type in a character"),
						menuButton([glyph("file-import"), "From a character sheet"], listCharacters, {"class": "text-button", "data-key": "party/import", "title": "With all their numbers, as players made them in this app"}),
						files,
					),
					canAdd && h("button", {"type": "button", "class": "button main", "data-key": "party/join", "onclick": () => { goBack(); join(session, party.file); }}, "Add to this encounter"),
				),
			];
		},
	});
	if (!known) document.querySelector(".party input")?.focus();
}
