// Your Words: a LARP Coder-style theme that repeats a text you choose (the extension's popup). The text is cleaned up, reaches
// the scene through two CSS variables, loops with no seam, changes live, and the sparks are its letters.
const test = require("node:test"), assert = require("node:assert/strict");
const fs = require("fs"), path = require("path"), os = require("os");
const H = require("./helpers.js");
let chromium; try { ({ chromium } = require("playwright")); } catch (_) { /* skipped below */ }

const EXT = path.join(__dirname, "..", "extension");
const ctx = { self: {} };
require("vm").runInNewContext(fs.readFileSync(path.join(EXT, "lib/themes.js"), "utf8"), ctx);
const X = ctx.self.WWText;

test("your text: cleaned, kept whole on one row, measured, quotes escaped", () => {
  assert.equal(X.clean("  hello \n  world  "), "hello world");
  assert.equal(X.clean("", "your words"), "your words");
  assert.equal(X.clean("x".repeat(80)).length, 40, "at most 40 characters");
  const v = X.vars('say "hi" \\o/');
  assert.equal(v["--yw-len"], String('say "hi" \\o/'.length + 1));
  assert.ok(v["--yw-text"].startsWith('"say\u00a0\\"hi\\"\u00a0\\\\o/ say'), "non-breaking spaces inside, quotes and backslashes escaped");
  assert.ok(v["--yw-text"].length > 9000 && v["--yw-text"].length < 12000, "enough to fill any screen, no more");
});

test("yourwords: scene reads the text from --yw-text and moves by whole phrases; files sized for Office; applies to files", async () => {
  const css = fs.readFileSync(path.join(EXT, "scenes/yourwords.css"), "utf8"), kb = (f) => fs.statSync(path.join(EXT, f)).size / 1024;
  assert.equal((css.match(/content:var\(--yw-text,/g) || []).length, 2, "both text layers");
  assert.match(css, /yw-left\{to\{transform:translate3d\(calc\(-1ch \* var\(--yw-len,11\) \* var\(--w,3\)\)/);
  assert.ok(H.THEMES.yourwords.text && H.THEMES.yourwords.fx === "text");
  assert.ok(kb("scenes/yourwords.css") < 12 && kb("backdrops/yourwords.gif") < 400 && kb("backdrops-wide/yourwords.gif") < 600 && kb("previews/yourwords.webp") < 20 && kb("teams-backgrounds/yourwords.jpg") < 600);
  for (const name of ["report.docx", "deck.pptx", "book.xlsx"]) {
    const i = await H.WT.inspect(await H.WT.apply(H.fixture(name), H.theme("yourwords"), {}, H.makeAssets, "test"));
    assert.equal(i.status, "intact", name); assert.equal(i.theme.id, "yourwords");
  }
});

test("yourwords in the real extension: your text in the scene, changed live, rows loop, sparks are its letters", { skip: !chromium && "playwright not installed", timeout: 120000 }, async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "wt-yw-"));
  const c = await chromium.launchPersistentContext(dir, { headless: false, args: ["--headless=new", `--disable-extensions-except=${EXT}`, `--load-extension=${EXT}`] });
  try {
    await c.route("https://min3scon.github.io/**", (r) => r.fulfill({ status: 404, body: "" }));
    await c.route("https://word-edit.officeapps.live.com/**", (r) => r.fulfill({ contentType: "text/html",
      body: '<!doctype html><html><body style="margin:0;background:#e6e6e6"><div id="canvas" style="position:absolute;inset:0;background:#e6e6e6"><div id="page" contenteditable="true" style="width:600px;height:800px;margin:40px auto;background:#fff">Hi</div></div></body></html>' }));
    let [sw] = c.serviceWorkers(); if (!sw) sw = await c.waitForEvent("serviceworker");
    await sw.evaluate(() => chrome.storage.sync.set({ theme: "yourwords", on: true, motion: "on", sparks: true, docs: {}, myText: "" }));
    const pg = await c.newPage();
    await pg.goto("https://word-edit.officeapps.live.com/we/wordeditorframe.aspx?WOPISrc=https%3A%2F%2Fexample%2Fwopi%2Ffiles%2F9");
    await pg.waitForSelector('#ww-bg[data-scene="yourwords"]', { state: "attached", timeout: 15000 });
    const text = () => pg.evaluate(() => getComputedStyle(document.querySelector("#ww-bg>i:nth-child(2)"), "::before").content.slice(0, 40));
    await pg.waitForFunction(() => getComputedStyle(document.getElementById("ww-bg")).getPropertyValue("--yw-len").trim() === "11");
    assert.ok((await text()).startsWith('"your\u00a0words your'), "the stand-in text until you set one");
    await sw.evaluate(() => chrome.storage.sync.set({ myText: "ship it" }));
    await pg.waitForFunction(() => getComputedStyle(document.getElementById("ww-bg")).getPropertyValue("--yw-len").trim() === "8", null, { timeout: 5000 });
    assert.ok((await text()).startsWith('"ship\u00a0it ship\u00a0it'), "your text, changed without reloading");
    const names = await pg.evaluate(() => [...document.querySelectorAll("#ww-bg>i")].flatMap((i) => i.getAnimations().map((a) => a.animationName)).sort());
    assert.deepEqual(names, ["ww-move", "yw-left", "yw-up"]);
    await pg.screenshot({ path: path.join(H.OUT, "yourwords-word.png") });
    await pg.click("#page"); await pg.keyboard.type("ab");
    await pg.waitForSelector("#ww-fx[data-fx=text]", { state: "attached", timeout: 5000 });
    assert.deepEqual((await pg.$$eval("#ww-fx>b", (b) => b.map((x) => x.textContent))).slice(0, 6), ["s", "h", "i", "p", "i", "t"], "sparks are your text's letters");
  } finally { await c.close(); }
});
