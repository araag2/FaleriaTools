/**
 * The only file that loads and saves. It talks to tools/server.py; a mobile version would replace just this file.
 * Every file comes with a version. Saving names the version the change started from, and is refused if the file has changed since.
 */

const ROOT = new URL("../../", import.meta.url);
let key = null;

/** The file on disk isn't the one that was loaded (for example after a `git pull`). */
export class ChangedOnDiskError extends Error {
	constructor (path) { super(`${path} was changed by something else since it was opened here.`); }
}

/** Connect to the local server. False if there is none, such as on the public site. */
export async function pStart () {
	try {
		const res = await fetch(new URL("api/session", ROOT));
		if (!res.ok) return false;
		({key} = await res.json());
	} catch (e) {
		return false;
	}
	// Tells the server that a window is open; it stops when the last one closes
	window.connection = new EventSource(new URL("api/alive", ROOT));
	return true;
}

/** {data, version} of a JSON file. */
export async function pLoad (path) {
	const res = await fetch(new URL(path, ROOT), {cache: "no-cache"});
	if (!res.ok) throw new Error(`Can't read ${path}.`);
	return {data: await res.json(), version: res.headers.get("ETag")};
}

async function pSend (method, path, version, body) {
	const headers = {"X-Key": key, ...(version ? {"If-Match": version} : {"If-None-Match": "*"})};
	const res = await fetch(new URL(path, ROOT), {method, headers, body});
	if (res.status === 412) throw new ChangedOnDiskError(path);
	if (!res.ok) throw new Error(`Can't save ${path}: ${(await res.json().catch(() => ({}))).error ?? res.status}`);
	return res.headers.get("ETag");
}

/** Save a JSON file and return its new version. Without a version, the file must not exist yet. */
export const pSave = (path, data, version) => pSend("PUT", path, version, `${JSON.stringify(data, null, "\t")}\n`);

export const pDelete = (path, version) => pSend("DELETE", path, version);

/** Copy a picture into homebrew/images/ and return the address the site uses for it. The same picture is stored once. */
export async function pSavePicture (file) {
	const [, stem, ext] = /^(.*?)(\.[^.]*)?$/.exec(file.name);
	const name = stem.replace(/[^A-Za-z0-9_-]+/g, "-").replace(/^[-_]+|-+$/g, "").toLowerCase() || "picture";
	for (let i = 1; ; i++) {
		const path = `homebrew/images/${name}${i > 1 ? `-${i}` : ""}${(ext ?? "").toLowerCase()}`;
		try {
			await pSend("PUT", path, null, file);
			return path;
		} catch (e) {
			if (!(e instanceof ChangedOnDiskError)) throw e; // else: the name is taken by another picture
		}
	}
}
