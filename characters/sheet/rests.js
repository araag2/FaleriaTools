import {h, toast} from "../../tools/shared/dom.js";
import {hitDiceLeft, hitPointsOf, spendHitDie, takeRest} from "../model/play.js";
import {averageOf} from "../model/rules.js";
import {drawPips} from "../uses.js";
import {glyph, signed} from "../view.js";
import {goBack, showDetails} from "../details.js";
import {rollDice} from "../model/dice.js";

/** Short rests, long rests, and dawn. */

const NAMES = {short: "Short rest", long: "Long rest", dawn: "Dawn"};

function rest (session, kind) {
	let back = [];
	session.change(it => { back = takeRest(it, session.sheet, kind); });
	const what = back.length > 5 ? `${back.slice(0, 4).join(", ")} and ${back.length - 4} more` : back.join(", ");
	toast(`${NAMES[kind]}: ${what ? `${what} came back.` : "nothing had to come back."}`, ["Undo", () => session.undo()]);
}

/** Hit dice can be spent before a short rest ends. */
function showShortRest (session) {
	const spend = (faces, value) => {
		const mod = session.sheet.abilities.con.mod;
		session.change(it => spendHitDie(it, session.sheet, faces, value + mod));
		toast(`You regain ${Math.max(0, value + mod)} hit points: ${value} ${signed(mod).replace(/^./, "$& ")}.`);
	};
	showDetails({
		title: "Short rest",
		subtitle: "Spend hit dice to heal, then finish the rest",
		draw: () => {
			const {character, sheet} = session;
			const isFull = hitPointsOf(character, sheet) >= sheet.hp.value;
			return [
				h("p", {}, "Hit points: ", h("b", {}, hitPointsOf(character, sheet)), ` of ${sheet.hp.value}`),
				hitDiceLeft(character, sheet).map(({faces, max, left}) => h("div", {class: "line hit-die"},
					h("strong", {}, `d${faces}`),
					drawPips(max, max - left, count => session.change(({state}) => { state.hitDice[faces] = count; }), `Hit dice d${faces}`),
					h("span", {class: "buttons"},
						h("button", {"type": "button", "class": "button", "disabled": !left || isFull, "data-key": `hit-die/${faces}/roll`, "onclick": () => spend(faces, rollDice(`1d${faces}`).total)}, "Roll"),
						h("button", {"type": "button", "class": "button", "disabled": !left || isFull, "data-key": `hit-die/${faces}/average`, "onclick": () => spend(faces, averageOf(faces))}, `Take ${averageOf(faces)}`),
					),
				)),
				h("button", {type: "button", class: "button main", onclick: () => { goBack(); rest(session, "short"); }}, "Finish the short rest"),
			];
		},
	});
}

export const restButtons = session => [["short", "mug-hot", () => showShortRest(session)], ["long", "campground", () => rest(session, "long")], ["dawn", "sunrise", () => rest(session, "dawn")]]
	.map(([kind, sign, onclick]) => h("button", {"type": "button", "class": "button", "title": kind === "dawn" ? "A new day: what comes back at dawn, such as the charges of items" : null, "data-key": `rest/${kind}`, onclick}, glyph(sign), kind === "dawn" ? "Pass dawn" : NAMES[kind]));
