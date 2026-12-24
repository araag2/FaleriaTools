import {glyph, segments} from "../view.js";
import {h, icon, toast} from "../../tools/shared/dom.js";
import {HP_STYLES, namesFor, usualRules, viewFor} from "../model/encounter/player-view.js";
import {isCode, newCode, Sender} from "../live.js";
import {layout, setLayout} from "./layout.js";
import {showDetails} from "../details.js";

/** Showing the fight to the players, on their own devices or a second screen (table.js). They follow a link, which stays the same for all fights. */

/** Where players open it if the DM runs the app on their own computer. */
const PUBLIC_SITE = "https://araag2.github.io/FaleriaTools/";
const isLocal = ["127.0.0.1", "localhost", "[::1]"].includes(location.hostname);
/** Set while this tab shares, so that it goes on after the page is loaded again. */
const IS_ON = "faleria-encounters-shared";

const setPlayers = more => setLayout({players: {...layout.players, ...more}});

class Sharing {
	/** Called when there is something new to say about the connection. */
	onChange = () => {};
	#sender = new Sender(() => this.onChange());
	/** The id of the encounter that the players see. */
	#shown = null;

	get state () { return this.#sender.state; }
	get isOn () { return this.state !== "off"; }
	get count () { return this.#sender.count; }
	/** Whether the DM ever used it: before that, nothing else needs to mention it. */
	get isKnown () { return isCode(layout.players?.code); }
	/** What the players see: see player-view.js. */
	get rules () { return {...usualRules(), ...layout.players}; }

	#pageOn = site => `${site}characters/#table/${layout.players.code}`;
	get link () { return this.#pageOn(isLocal ? PUBLIC_SITE : document.baseURI); }
	get linkHere () { return this.#pageOn(document.baseURI); }

	start () {
		if (!this.isKnown) setPlayers({code: newCode()});
		sessionStorage.setItem(IS_ON, "1");
		this.#sender.start(layout.players.code);
	}
	stop () {
		sessionStorage.removeItem(IS_ON);
		this.#sender.stop();
	}
	/** Go on after the page was loaded again. */
	resume () { if (this.isKnown && sessionStorage.getItem(IS_ON)) this.start(); }

	renew () {
		setPlayers({code: newCode()});
		if (this.isOn) this.start();
	}
	setRules (more) { setPlayers(more); }

	/** After each change. While the DM prepares another encounter, the players still see the fight that is on. */
	show ({encounter, table}) {
		if (!this.isOn) return;
		if (encounter.combat) this.#shown = encounter.id;
		else if (this.#shown !== encounter.id) return;
		this.#sender.send(JSON.stringify({view: viewFor(encounter, table, this.rules)}));
	}
	/** What the players call everyone: a Map from id to name, or null while nothing is shared. */
	namesFor ({table}) { return this.isOn ? namesFor(table, this.rules) : null; }
}
export const sharing = new Sharing();

/* ----- What the DM sees of it ----- */

const devices = count => count ? `${count} ${count === 1 ? "device is" : "devices are"} watching.` : "Nobody is watching yet.";
const SAYS = {
	connecting: () => "Connecting...",
	on: () => devices(sharing.count),
	taken: () => "This link is in use, probably in another tab. Trying again...",
	trouble: () => "There is no connection. Trying again...",
};

async function pCopy () {
	try {
		await navigator.clipboard.writeText(sharing.link);
		toast("The link is copied.");
	} catch {
		document.querySelector(".share-link input")?.select();
		toast("Press Ctrl+C to copy the link.");
	}
}

const drawLink = ({encounter}) => [
	h("p", {class: `share-state is-${sharing.state}`}, h("i", {}), SAYS[sharing.state]()),
	h("div", {class: "share-link"},
		h("input", {"type": "text", "readOnly": true, "value": sharing.link, "ariaLabel": "The link for your players", "data-key": "share/link", "onfocus": evt => evt.target.select()}),
		h("button", {"type": "button", "class": "button main", "data-key": "share/copy", "onclick": pCopy}, glyph("copy"), "Copy the link"),
	),
	h("p", {class: "hint"}, `It stays the same for all your fights.${encounter.combat ? "" : " They see a fight once it starts, and never what you prepare."}`),
	h("div", {class: "share-actions"},
		h("a", {class: "text-button", href: sharing.linkHere, target: "_blank", rel: "noopener"}, icon("site"), "See what they see"),
		h("button", {"type": "button", "class": "text-button", "data-key": "share/renew", "title": "The one from before then stops working", "onclick": () => { sharing.renew(); toast("There is a new link. The one from before doesn't work any more."); }}, icon("undo"), "Make a new link"),
		h("button", {"type": "button", "class": "text-button is-danger", "data-key": "share/stop", "onclick": () => sharing.stop()}, icon("close"), "Stop sharing"),
	),
];
const drawStart = () => [
	h("p", {}, "Your players open a link, and see the order of turns on their phones. It also works for a second screen on the table."),
	h("button", {"type": "button", "class": "button main", "data-key": "share/start", "onclick": () => sharing.start()}, glyph("tower-broadcast"), "Start sharing"),
	h("p", {class: "hint"}, "Everyone who has the link can watch. To find each other, the devices use the free service PeerJS, which gets to know their internet addresses. The fight goes directly from your device to theirs, encrypted."),
];

/** [rule, label] */
const CHECKS = [["names", "Names and pictures"], ["ac", "Armor class"], ["effects", "Conditions and spells"], ["tags", "Your own tags, also those on characters"]];
function drawRules (session) {
	const {rules} = sharing;
	const set = more => {
		sharing.setRules(more);
		session.show();
	};
	return h("section", {class: "share-rules"},
		h("h3", {}, "What they see of monsters"),
		h("div", {class: "share-hp"}, h("span", {}, "Hit points"), segments(HP_STYLES, rules.hp, hp => set({hp}), {key: "share/hp"})),
		CHECKS.map(([rule, label]) => h("label", {class: "check"}, h("input", {"type": "checkbox", "checked": rules[rule], "data-key": `share/${rule}`, "onchange": evt => set({[rule]: evt.target.checked})}), label)),
		h("p", {class: "hint"}, "To hide a monster, or to give it another name for them, open its ··· menu. They never see those in reserve."),
	);
}

export const showSharing = session => showDetails({
	title: "Share with players",
	draw: () => h("div", {class: "share"}, sharing.isOn ? drawLink(session) : drawStart(), drawRules(session)),
});

/** For the top of the page: whether it is on, and how many watch. */
export function sharingButton (session) {
	const button = h("button", {type: "button", class: "icon-button share-button", onclick: () => showSharing(session)}, glyph("tower-broadcast"), h("span", {}));
	const draw = () => {
		const {isOn, state, count} = sharing;
		button.title = isOn ? `Shared with players: ${SAYS[state]()}` : "Share with players";
		button.ariaLabel = button.title;
		button.classList.toggle("is-on", isOn);
		button.classList.toggle("is-waiting-for-it", isOn && state !== "on");
		button.lastChild.textContent = count || "";
	};
	draw();
	return {el: button, draw};
}
