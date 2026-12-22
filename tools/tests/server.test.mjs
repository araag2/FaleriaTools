import assert from "node:assert/strict";
import {Buffer} from "node:buffer";
import {spawn} from "node:child_process";
import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import {after, before, test} from "node:test";

const books = fs.mkdtempSync(path.join(os.tmpdir(), "faleria-server-"));
const inBooks = name => path.join(books, name);
let server, origin, key;

before(async () => {
	fs.mkdirSync(inBooks("homebrew"));
	fs.writeFileSync(inBooks("homebrew/A.json"), "{\"a\":1}");
	fs.writeFileSync(inBooks("homebrew/index.json"), "{\"toImport\":[]}");
	server = spawn("python", ["tools/server.py", "--no-window", "--port", "0", "--books", books]);
	origin = new URL(String(await new Promise((resolve, reject) => {
		server.stdout.once("data", resolve);
		server.stderr.once("data", err => reject(new Error(String(err))));
	})).trim()).origin;
	({key} = await (await fetch(`${origin}/api/session`)).json());
});

after(() => {
	server.kill();
	fs.rmSync(books, {recursive: true});
});

/** A request as another program could send it, with any path and headers. Gives its status. */
const pRequest = (method, url, {headers = {}, body} = {}) => new Promise((resolve, reject) => {
	const req = http.request(origin, {method, path: url, headers: {...headers, ...(body ? {"Content-Length": Buffer.byteLength(body)} : {})}}, res => {
		res.resume();
		resolve({status: res.statusCode, version: res.headers.etag, type: res.headers["content-type"], allowed: res.headers["access-control-allow-origin"]});
	});
	req.on("error", reject);
	req.end(body);
});
const pPut = (url, body, headers = {"If-None-Match": "*"}) => pRequest("PUT", url, {body, headers: {"X-Key": key, ...headers}});

test("reading", async () => {
	assert.deepEqual([(await pRequest("GET", "/tools/editor/")).type, (await pRequest("GET", "/tools/editor/app.js")).type], ["text/html; charset=utf-8", "text/javascript; charset=utf-8"]);
	const {status, version} = await pRequest("GET", "/homebrew/A.json");
	assert.equal(status, 200);
	assert.equal((await pRequest("GET", "/homebrew/A.json", {headers: {"If-None-Match": version}})).status, 304);
	for (const url of ["/nothing.html", "/.git/config", "/%2egit/config", "/GIT~1/config", "/../../secret.txt", "/..%2f..%2fsecret.txt", "/..%5c..%5csecret.txt", "/homebrew/../../x.txt", "/C:/Windows/win.ini", "/C%3a%5cWindows%5cwin.ini"]) assert.equal((await pRequest("GET", url)).status, 404, url);
});

test("saving needs the version it started from", async () => {
	const {version} = await pRequest("GET", "/homebrew/A.json");
	const saved = await pPut("/homebrew/A.json", "{\"a\":2}", {"If-Match": version});
	assert.equal(saved.status, 200);
	assert.equal((await pPut("/homebrew/A.json", "{\"a\":3}", {"If-Match": version})).status, 412);
	assert.equal((await pPut("/homebrew/A.json", "{\"a\":3}")).status, 412);
	assert.equal((await pPut("/homebrew/A.json", "{\"a\":3}", {})).status, 412);
	assert.equal(fs.readFileSync(inBooks("homebrew/A.json"), "utf8"), "{\"a\":2}");
	assert.equal((await pPut("/homebrew/A.json", "{\"a\":3}", {"If-Match": saved.version})).status, 200);
	assert.equal((await pPut("/homebrew/A.json", "{oops", {"If-Match": saved.version})).status, 400);
	assert.deepEqual(fs.readdirSync(inBooks("homebrew")).filter(it => it.endsWith(".tmp")), []);
});

test("new files, pictures and deleting", async () => {
	assert.equal((await pPut("/homebrew/New.json", "{}")).status, 200);
	assert.equal((await pPut("/homebrew/images/a.png", "picture")).status, 200);
	assert.equal((await pPut("/homebrew/images/a.png", "picture")).status, 200); // the same picture again
	assert.equal((await pPut("/homebrew/images/a.png", "another")).status, 412);
	assert.equal((await pPut("/faleria-config.json", "{}")).status, 200);
	const {version} = await pRequest("GET", "/homebrew/New.json");
	const remove = (url, headers) => pRequest("DELETE", url, {headers: {"X-Key": key, ...headers}});
	assert.equal((await remove("/homebrew/New.json", {"If-Match": "\"old\""})).status, 412);
	assert.equal((await remove("/homebrew/New.json", {"If-Match": version})).status, 200);
	assert.ok(!fs.existsSync(inBooks("homebrew/New.json")));
	for (const url of ["/homebrew/index.json", "/homebrew/images/a.png", "/faleria-config.json"]) assert.equal((await remove(url, {"If-Match": (await pRequest("GET", url)).version})).status, 403, url);
});

test("nothing else can be written", async () => {
	const urls = ["/js/utils.js", "/index.html", "/data/spells/index.json", "/tools/server.py", "/homebrew/a.js", "/homebrew/sub/a.json", "/homebrew/images/a.html", "/homebrew/images/../../a.png", "/homebrew/..%2fa.json", "/homebrew/%2e%2e/a.json", "/.git/hooks/a.json", "/homebrew/.a.json"];
	for (const url of urls) assert.equal((await pPut(url, "{}")).status, 403, url);
});

test("other web pages can't use it", async () => {
	for (const headers of [{}, {"X-Key": ""}, {"X-Key": "wrong"}]) assert.equal((await pRequest("PUT", "/homebrew/B.json", {body: "{}", headers: {"If-None-Match": "*", ...headers}})).status, 403);
	// A page on a name that points to this computer
	assert.equal((await pRequest("GET", "/api/session", {headers: {Host: "evil.example"}})).status, 403);
	assert.equal((await pPut("/homebrew/B.json", "{}", {"If-None-Match": "*", Host: "evil.example"})).status, 403);
	// Browsers only let other pages read an answer that says so
	assert.equal((await pRequest("GET", "/api/session", {headers: {Origin: "https://evil.example"}})).allowed, undefined);
	assert.notEqual((await pRequest("OPTIONS", "/homebrew/B.json", {headers: {Origin: "https://evil.example"}})).status, 200);
});
