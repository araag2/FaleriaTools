import {h} from "../tools/shared/dom.js";

/**
 * The only file that connects devices. One sends texts, under a code of its own, and all that know the code receive them. The other way, nothing is read.
 *
 * The library of the site for this, PeerJS, uses a free public service to introduce the devices to each other: that gets to know the code and their internet addresses.
 * The texts go directly from one to the other, encrypted, and through a relay only where a network doesn't allow that.
 */

/** Sent every few seconds, so that the others can tell a quiet connection from a lost one. */
const HERE = "";
const BEAT = 5000;
const PATIENCE = 16000;
/** How long to wait before each new try. */
const WAITS = [1500, 4000, 8000, 15000];
const MOST_DEVICES = 40;
const MOST_TEXT = 500_000;

const LETTERS = "abcdefghjkmnpqrstuvwxyz23456789"; // none that look alike
/** A new code that nobody can guess, such as "k7mq-3fxa-t2wd". */
export function newCode () {
	const letters = [...crypto.getRandomValues(new Uint32Array(12))].map(it => LETTERS[it % LETTERS.length]);
	return [0, 4, 8].map(i => letters.slice(i, i + 4).join("")).join("-");
}
export const isCode = txt => /^[a-z0-9]{4}(-[a-z0-9]{4}){2}$/.test(txt ?? "");

let pLibrary = null;
const pGetLibrary = () => pLibrary ??= new Promise((resolve, reject) => {
	const el = h("script", {src: "lib/peerjs.js"});
	el.onload = () => resolve(globalThis.Peer);
	el.onerror = () => {
		pLibrary = null;
		el.remove();
		reject(new Error("The library for connections can't be loaded."));
	};
	document.head.append(el);
});

/** Register with the service: `peer` is the one from before, if it only lost the service. `prepare(peer)` is called for a new one. */
async function pRegister (peer, id, {signal, prepare}) {
	const Peer = await pGetLibrary();
	signal.throwIfAborted();
	if (peer?.open) return peer;
	const isAgain = !!peer && !peer.destroyed;
	const now = isAgain ? peer : new Peer(id);
	if (isAgain) now.reconnect();
	else prepare(now);
	return new Promise((resolve, reject) => {
		const timer = setTimeout(() => { now.destroy(); reject(new Error("The service doesn't answer.")); }, PATIENCE);
		const settle = fn => it => {
			clearTimeout(timer);
			now.off("open", done);
			now.off("error", fail);
			fn(it);
		};
		const done = settle(() => resolve(now));
		const fail = settle(reject);
		now.on("open", done);
		now.on("error", fail);
	});
}

/** Do `pTry()` again and again until it is stopped. The pauses in between get longer, until it calls `isFine()`, and end at once when the user comes back to the page. */
function keepTrying (pTry) {
	const controller = new AbortController();
	const {signal} = controller;
	let tries = 0;
	let wake = () => {};
	const isFine = () => { tries = 0; };
	document.addEventListener("visibilitychange", () => { if (!document.hidden) wake(); }, {signal});
	addEventListener("online", () => wake(), {signal});
	(async () => {
		while (!signal.aborted) {
			await pTry({signal, isFine});
			if (signal.aborted) return;
			await new Promise(resolve => {
				wake = resolve;
				setTimeout(resolve, WAITS[Math.min(tries++, WAITS.length - 1)]);
			});
		}
	})();
	return controller;
}

/**
 * Sends the same text to every device that asks for it, and the next one once there is one. `onChange` is called when the `state` or the `count` of devices changes:
 *   "off", "connecting", "on", "taken" if another tab or device uses the code, or "trouble" if there is no way to the service. It keeps trying until `stop`.
 */
export class Sender {
	state = "off";
	#onChange;
	#text = HERE;
	#peer = null;
	#links = new Set();
	#work = null;

	constructor (onChange) { this.#onChange = onChange; }

	get count () { return this.#links.size; }

	#say (state) {
		if (this.state === state) return;
		this.state = state;
		this.#onChange();
	}
	#tell (txt) { for (const it of this.#links) if (it.open) it.send(txt); }

	/** What they see from now on. */
	send (txt) {
		if (txt === this.#text) return;
		this.#text = txt;
		this.#tell(txt);
	}

	#welcome (link) {
		const leave = () => { if (this.#links.delete(link)) this.#onChange(); };
		link.on("open", () => {
			if (this.#links.size >= MOST_DEVICES) return link.close();
			this.#links.add(link);
			link.send(this.#text);
			this.#onChange();
		});
		link.on("close", leave);
		link.on("error", leave);
	}

	start (code) {
		this.stop();
		this.#say("connecting");
		this.#work = keepTrying(async ({signal, isFine}) => {
			try {
				const peer = await pRegister(this.#peer, code, {
					signal,
					prepare: it => {
						this.#peer = it;
						it.on("connection", link => this.#welcome(link));
					},
				});
				if (signal.aborted) return;
				isFine();
				this.#say("on");
				await new Promise(resolve => { peer.once("disconnected", resolve); });
				if (!signal.aborted) this.#say("connecting");
			} catch (e) {
				if (!signal.aborted) this.#say(e.type === "unavailable-id" ? "taken" : "trouble");
			}
		});
		const {signal} = this.#work;
		const beat = setInterval(() => this.#tell(HERE), BEAT);
		signal.addEventListener("abort", () => clearInterval(beat));
		// So that the code is free at once when the page is loaded again
		addEventListener("pagehide", () => this.#peer?.destroy(), {signal});
	}

	stop () {
		this.#work?.abort();
		this.#work = null;
		this.#links.clear();
		this.#peer?.destroy();
		this.#peer = null;
		this.#text = HERE;
		this.#say("off");
	}
}

/** Listen to the sender until the connection ends or it falls silent. Throws an error if there was none. */
const pListen = (peer, code, {onOpen, onText}) => new Promise((resolve, reject) => {
	const link = peer.connect(code, {reliable: true});
	if (!link) return reject(new Error("There is no connection to the service."));
	let heard = Date.now();
	let isOpen = false;
	const end = e => {
		clearInterval(watch);
		peer.off("error", fail);
		link.close();
		if (isOpen) resolve();
		else reject(e ?? new Error("The other device doesn't answer."));
	};
	const watch = setInterval(() => { if (Date.now() - heard > PATIENCE) end(); }, 1000);
	// Once they are connected, they don't need the service any more
	const fail = e => { if (!isOpen) end(e); };
	peer.on("error", fail);
	link.on("open", () => {
		isOpen = true;
		heard = Date.now();
		onOpen();
	});
	link.on("data", txt => {
		heard = Date.now();
		if (typeof txt === "string" && txt !== HERE && txt.length < MOST_TEXT) onText(txt);
	});
	link.on("close", () => end());
	link.on("error", end);
});

/**
 * Receive what is sent under a code: `onText(txt)` gets each text, and `onState(state)` "connecting", "on", "away" if nobody sends at the moment,
 * or "trouble" if there is no way to connect. It keeps trying. Gives the function to stop.
 */
export function receive (code, {onText, onState}) {
	let peer = null;
	onState("connecting");
	const work = keepTrying(async ({signal, isFine}) => {
		const say = state => { if (!signal.aborted) onState(state); };
		try {
			await pRegister(peer, crypto.randomUUID(), {signal, prepare: it => { peer = it; }});
			if (signal.aborted) return;
			await pListen(peer, code, {
				onText: txt => { if (!signal.aborted) onText(txt); },
				onOpen: () => {
					isFine();
					say("on");
				},
			});
			say("connecting");
		} catch (e) {
			say(e.type === "peer-unavailable" ? "away" : "trouble");
		}
	});
	work.signal.addEventListener("abort", () => peer?.destroy());
	addEventListener("pagehide", () => peer?.destroy(), {signal: work.signal});
	return () => work.abort();
}
