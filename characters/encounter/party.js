import {addParty, newMember, newParty} from "../model/encounter/encounter.js";
import {goBack, showDetails} from "../details.js";
import {h, icon, iconButton, toast} from "../../tools/shared/dom.js";
import {Session} from "../session.js";

/** The party: the players' characters, with the numbers that the DM needs. It is saved once, for all encounters. */

class PartySession extends Session {
	work ({members}) { return {title: members.map(it => it.name).filter(Boolean).join(", ")}; }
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
		subtitle: "Type in what you need to know. It is saved for all your encounters.",
		isWide: true,
		draw: () => {
			const {file} = party;
			const canAdd = file.members.length > 0 && !isHere(session, file);
			return [
				h("div", {class: "party"},
					h("div", {class: "party-labels", ariaHidden: "true"}, FIELDS.map(([, label, title = label]) => h("span", {title}, label))),
					h("ul", {}, file.members.map(drawMember)),
				),
				h("div", {class: "party-foot"},
					h("button", {"type": "button", "class": "text-button", "data-key": "party/add", "onclick": add}, icon("add"), "Add a character"),
					canAdd && h("button", {"type": "button", "class": "button main", "data-key": "party/join", "onclick": () => { goBack(); join(session, party.file); }}, "Add to this encounter"),
				),
			];
		},
	});
	if (!known) document.querySelector(".party input")?.focus();
}
