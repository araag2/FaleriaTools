/**
 * Keeps the app and the books on the device, so that it opens at once and without internet. This is a service worker: it runs on its own and sees every request of the app.
 *
 * All files of a version are in one cache. The app says which ones it uses (install.js), so there is no list to maintain. It always opens from there, and then this looks
 * whether the site was published again. If so, it gets the whole new version into another cache, which replaces the old one once it is complete: two versions never mix.
 */

const {caches, clients, skipWaiting} = globalThis;
const APP = new URL("./", location).href;
const SITE = new URL("../", location).href;
const PREFIX = "faleria-characters/";
/** What only complete caches have. */
const COMPLETE = `${APP}complete`;
const AT_ONCE = 8;
const MINUTE = 60 * 1000;

/* ----- The version on this device ----- */

async function pFindCurrent () {
	for (const name of await caches.keys()) {
		if (!name.startsWith(PREFIX)) continue;
		const cache = await caches.open(name);
		if (await cache.match(COMPLETE)) return cache;
	}
	return null;
}
let current = null;
const pGetCurrent = () => current ??= pFindCurrent();

/** GitHub Pages gives every file the time at which the site was published. */
const publishedAt = response => Date.parse(response.headers.get("Last-Modified") ?? "") || 0;
const versionOf = response => response.headers.get("Last-Modified") ?? response.headers.get("ETag") ?? "";

/* ----- Getting files ----- */

/**
 * What a file needs: the scripts and styles of the page, what a script of the app imports, and the books that the creatures of a book build on.
 * So a new version can have more files than the app knew of.
 */
async function pReadLinks (url, response) {
	if (url === APP) return [...(await response.text()).matchAll(/<(?:script|link)\b[^>]*\b(?:src|href)="([^"]+)"/g)].map(it => new URL(it[1], SITE).href);
	if (url.startsWith(`${SITE}data/bestiary/bestiary-`)) {
		const {dependencies, otherSources} = (await response.json())._meta ?? {};
		return [...dependencies?.monster ?? [], ...Object.keys(otherSources?.monster ?? {})].map(it => `${SITE}data/bestiary/bestiary-${it.toLowerCase()}.json`);
	}
	if (!url.endsWith(".js") || ![APP, `${SITE}tools/shared/`].some(it => url.startsWith(it))) return [];
	return [...(await response.text()).matchAll(/\b(?:from|import)\s*"(\.[^"]+)"/g)].map(it => new URL(it[1], url).href);
}

/** Otherwise, the browser would use what it still has in its memory instead of asking here, also after an update. */
function toStored (response) {
	const headers = new Headers(response.headers);
	headers.set("Cache-Control", "no-cache");
	return new Response(response.body, {status: response.status, headers});
}

/** Store a file, and give what it needs. One that is gone is left out. */
async function pStore (cache, url, {since, how}) {
	const response = await fetch(url, {cache: how});
	if (response.status === 404) return [];
	if (!response.ok || (since && publishedAt(response) < since)) throw new Error(`Not there yet: ${url}`);
	const links = await pReadLinks(url, response.clone());
	await cache.put(url, toStored(response));
	return links;
}

/** Store files and everything that they need. It fails as a whole, for example without a connection, or if one is from before `since`. */
async function pFill (cache, urls, {since = 0, how = "default"} = {}) {
	const all = new Set();
	while (urls.length) {
		for (const it of urls) all.add(it);
		const links = [];
		const waiting = [...urls];
		await Promise.all(Array.from({length: AT_ONCE}, async () => {
			while (waiting.length) links.push(...await pStore(cache, waiting.shift(), {since, how}));
		}));
		urls = [...new Set(links)].filter(it => it.startsWith(SITE) && !all.has(it));
	}
}

/** Get everything, and only then use it. `page` is the page of the app, just fetched. */
async function pGetVersion (page, urls, how) {
	const name = `${PREFIX}${versionOf(page)}`;
	await caches.delete(name); // what an earlier try left
	const cache = await caches.open(name);
	// For some minutes after publishing, the server can still have older files
	const isNew = Date.now() - publishedAt(page) < 15 * MINUTE;
	try {
		await pFill(cache, [APP, ...urls], {how, since: isNew ? publishedAt(page) - MINUTE : 0});
		await cache.put(COMPLETE, new Response(""));
	} catch (e) {
		await caches.delete(name);
		throw e;
	}
	current = Promise.resolve(cache);
	for (const other of await caches.keys()) if (other.startsWith(PREFIX) && other !== name) await caches.delete(other);
}

/** Only one of these at a time: the next one starts when the one before is done, also if that failed. */
let last = Promise.resolve();
const pInTurn = pFn => last = last.catch(() => {}).then(pFn);

/** Keep the files that the app says it uses. */
const pKeep = urls => pInTurn(async () => {
	const cache = await pGetCurrent();
	if (!cache) return pGetVersion(await fetch(APP, {cache: "no-cache"}), urls);
	const known = new Set((await cache.keys()).map(it => it.url));
	await pFill(cache, urls.filter(it => !known.has(it)));
});

/** Look for a new version, and tell the app once it is here. */
const pUpdate = () => pInTurn(async () => {
	const cache = await pGetCurrent();
	if (!cache) return;
	const page = await fetch(APP, {cache: "no-cache"});
	if (!page.ok || versionOf(page) === versionOf(await cache.match(APP))) return;
	await pGetVersion(page, (await cache.keys()).map(it => it.url).filter(it => it !== COMPLETE), "no-cache");
	for (const it of await clients.matchAll()) it.postMessage({isUpdated: true});
});

/* ----- What the browser tells ----- */

addEventListener("install", () => skipWaiting());
addEventListener("activate", evt => evt.waitUntil(clients.claim()));

addEventListener("message", evt => {
	const {keep, isCheck} = evt.data;
	if (keep) evt.waitUntil(pKeep(keep).then(() => evt.source.postMessage({isReady: true}), () => {})); // without a connection, the next time
	if (isCheck) evt.waitUntil(pUpdate().catch(() => {}));
});

addEventListener("fetch", evt => {
	const {request} = evt;
	if (request.method !== "GET" || !request.url.startsWith(SITE)) return;
	const isPage = request.mode === "navigate";
	const url = isPage ? APP : request.url.split("#")[0];
	evt.respondWith((async () => {
		const cache = await pGetCurrent();
		const found = await cache?.match(url);
		if (found) return found;
		const response = await fetch(request);
		if (cache && response.ok && !isPage) evt.waitUntil(cache.put(url, toStored(response.clone())));
		return response;
	})());
	if (isPage) evt.waitUntil(pUpdate().catch(() => {}));
});
