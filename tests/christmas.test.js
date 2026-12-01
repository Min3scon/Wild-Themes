// The Christmas themes (Christmas Eve and Snowy Pines): snow is their only motion, the carols are well formed and play
// in one place, the festive-word trail follows typing, and the scene works in Canva's editor.
const test = require("node:test"), assert = require("node:assert/strict");
const fs = require("fs"), path = require("path"), os = require("os"), vm = require("vm");
const H = require("./helpers.js");
let chromium; try { ({ chromium } = require("playwright")); } catch (_) { /* skipped below */ }

const ROOT = path.join(__dirname, ".."), EXT = path.join(ROOT, "extension");
const XMAS = ["christmas", "snowypines"];
const music = () => { const ctx = { self: {} }; vm.runInNewContext(fs.readFileSync(path.join(EXT, "lib/music.js"), "utf8"), ctx); return ctx.self.WWMusic; };

test("Christmas themes: snow is the only motion, scenes and pictures sized for Office, music and word trail set", () => {
  const kb = (f) => fs.statSync(path.join(EXT, f)).size / 1024;
  for (const id of XMAS) {
    const t = H.THEMES[id], css = fs.readFileSync(path.join(EXT, "scenes", `${id}.css`), "utf8");
    assert.equal(t.music, "carols"); assert.equal(t.fx, "xmas");
    const names = [...css.matchAll(/animation:([\w-]+)/g)].map((m) => m[1]);
    assert.deepEqual([...new Set(names)].sort(), ["xs-26", "xs-48", "xs-90"], id + ": three snow layers, nothing else moves");
    for (const n of [26, 48, 90]) assert.match(css, new RegExp(`inset:-${n}vmin 0 0;[^}]*xs-${n} `), id + ": each snow layer is one tile taller than the screen and slides by one tile");
    assert.ok(kb(`scenes/${id}.css`) < 48, id + ": scene stays small");
    assert.ok(kb(`backdrops/${id}.gif`) < 400 && kb(`backdrops-wide/${id}.gif`) < 600 && kb(`previews/${id}.webp`) < 20 && kb(`teams-backgrounds/${id}.jpg`) < 600, id + ": picture sizes");
  }
});

for (const id of XMAS) test(`${id}: applies to Word, PowerPoint and Excel files`, async () => {
  for (const name of ["report.docx", "deck.pptx", "book.xlsx"]) {
    const out = await H.WT.apply(H.fixture(name), H.theme(id), {}, H.makeAssets, "test");
    const i = await H.WT.inspect(out);
    assert.equal(i.status, "intact", name + ": " + JSON.stringify(i.problems)); assert.equal(i.theme.id, id);
  }
});

test("carols: every bar adds up, the bass and bells keep time, notes in a singable range", () => {
  const M = music();
  assert.ok(M.has("carols") && !M.has("nope"));
  for (const id of M.PLAYLISTS.carols) {
    const s = M.SONGS[id], { beats, events } = M.events(id);
    const mel = events.filter((e) => e[1] == "mel"), end = mel.reduce((a, e) => Math.max(a, e[0] + e[3]), 0);
    assert.equal(end, beats, id + ": the melody fills the song exactly");
    assert.equal(beats, s.pickup + s.bass.split(" ").length * s.bar, id + ": one bass root per bar");
    // no melody note crosses a bar line
    for (const [b, , , d] of mel) if (b >= s.pickup) assert.ok(Math.floor((b - s.pickup) / s.bar + 1e-9) === Math.floor((b + d - s.pickup - 1e-9) / s.bar), `${id}: note at beat ${b} stays in its bar`);
    assert.ok(mel.every((e) => e[2] >= 60 && e[2] <= 84), id + ": melody between C4 and C6");
    assert.ok(events.filter((e) => e[1] == "bell").length >= s.bass.split(" ").length, id + ": sleigh bells every bar");
  }
});

test("Canva is in the content-script matches and host permissions (all of www.canva.com: it moves into a design without a page load)", () => {
  const m = JSON.parse(fs.readFileSync(path.join(EXT, "manifest.json"), "utf8"));
  assert.ok(m.content_scripts[0].matches.includes("https://www.canva.com/*") && m.host_permissions.includes("https://www.canva.com/*"));
  assert.ok(!m.content_scripts[0].matches.some((x) => /canva\.com\/\*\.|\*\.canva/.test(x)), "only www.canva.com");
  assert.ok(m.content_scripts[0].js.indexOf("lib/music.js") < m.content_scripts[0].js.indexOf("content.js"));
});

const WORD = "https://word-edit.officeapps.live.com/we/wordeditorframe.aspx?WOPISrc=https%3A%2F%2Fexample%2Fwopi%2Ffiles%2F2";
const CANVA = "https://www.canva.com/design/DAGxmas123/edit";
// Canva's home page: clicking a design swaps the page for the editor without a page load (as Canva does)
const CANVA_HOME = (editor) => `<!doctype html><html><body style="margin:0;background:#fff"><div id="home" style="position:fixed;inset:0;background:#f6f7f8">
<a id="open" href="/design/DAGhome42/edit" style="display:block;margin:200px auto;width:200px;height:120px;background:#ccc">A design</a></div>
<script>document.getElementById("open").onclick = (e) => { e.preventDefault(); history.pushState({}, "", "/design/DAGhome42/edit");
  const d = new DOMParser().parseFromString(${JSON.stringify(editor)}, "text/html");
  document.body.style.cssText = d.body.style.cssText; document.body.replaceChildren(...d.body.childNodes); };</script></body></html>`;
// a stand-in for Canva's editor that doesn't scroll natively: the workspace clips and its content is moved with a transform,
// a dark workspace, and a page made of pictures and text boxes
// Like real apps, everything sits in one full-window frame with its own colour, and the narrow side bar has none of its own.
const CANVA_NOSCROLL = `<!doctype html><html><body style="margin:0;background:#fff"><div id="root" style="position:fixed;inset:0;background:#18191b">
<div id="bar" style="position:fixed;inset:0 0 auto;height:56px;background:#252627"></div>
<div id="side" style="position:fixed;left:0;top:56px;bottom:0;width:72px"><b style="display:block;margin:20px;height:30px;background:#444"></b></div>
<div id="panel" style="position:fixed;left:72px;top:56px;bottom:0;width:340px;background:#1e1f21"></div>
<main id="ws" style="position:fixed;left:412px;right:0;top:56px;bottom:48px;overflow:hidden;background:#0e0e10">
  <div id="mover" style="transform:translate(0,-30px)"><div style="height:60px"></div>
    <div id="page" style="position:relative;width:620px;height:440px;margin:0 auto;background:#fdf6e3">
      <div style="position:absolute;left:20px;top:20px;width:280px;height:200px;background:#c0392b"></div>
      <div style="position:absolute;left:320px;top:20px;width:280px;height:400px;background:#27ae60"></div>
      <p contenteditable="true" style="position:absolute;left:20px;top:240px;margin:0">Merry Christmas</p></div>
    <div id="page2" style="position:relative;width:620px;height:440px;margin:40px auto;background:#fff"></div>
  </div></main>
<div id="foot" style="position:fixed;left:412px;right:0;bottom:0;height:48px;background:#252627"></div></div></body></html>`;
// the grey drawn as its own layer behind the pages (not around them), in a frame; a side panel of page-sized thumbnails
const CANVA_LAYER = `<!doctype html><html><body style="margin:0"><div id="root" style="position:fixed;inset:0;background:#f0f1f5">
<div id="bar" style="position:fixed;inset:0 0 auto;height:56px;background:#ffffff"></div>
<div id="panel" style="position:fixed;left:0;top:56px;bottom:0;width:360px;background:#fff;overflow:hidden">
  ${Array.from({ length: 8 }, (_, i) => `<div class="thumb" style="display:inline-block;width:150px;height:100px;margin:12px;background:hsl(${i * 40},60%,60%)"></div>`).join("")}</div>
<div id="ws" style="position:fixed;left:360px;right:0;top:56px;bottom:0">
  <div id="greyl" style="position:absolute;inset:0;background:#ebecf0"></div>
  <div id="pages" style="position:absolute;inset:0;overflow:hidden"><div id="page" style="position:relative;width:640px;height:420px;margin:60px auto;background:#fdf6e3">
    <p contenteditable="true" style="margin:30px">Happy holidays</p></div></div>
</div></div></body></html>`;
// modelled on the real editor (a screenshot of it): a gradient top bar; below it one panel, light or dark, runs behind the icon
// rail (no colour of its own), the area holding the slide (a floating toolbar over it) and the page strip at the bottom
const CANVA_REAL = (panel) => `<!doctype html><html><body style="margin:0;font:13px sans-serif">
<header id="top" style="position:fixed;inset:0 0 auto;height:58px;background:linear-gradient(90deg,#00c4cc,#7d2ae8)"></header>
<div id="app" style="position:fixed;left:0;right:0;top:58px;bottom:0;background:${panel}">
  <nav id="rail" style="position:absolute;left:0;top:0;bottom:0;width:72px">${["Templates", "Elements", "Text", "Uploads"].map((x) => `<div style="height:72px;text-align:center">${x}</div>`).join("")}</nav>
  <section id="area" style="position:absolute;left:72px;right:0;top:0;bottom:130px;overflow:auto">
    <div id="tools" style="position:absolute;left:50%;top:8px;transform:translateX(-50%);width:410px;height:40px;border-radius:10px;background:#fff;box-shadow:0 1px 4px #0003"></div>
    <div id="page" style="width:1223px;height:600px;margin:56px auto 0;background:#0b0f4a"><h1 contenteditable="true" style="margin:0;padding:10px;color:#fff">Refrences</h1></div>
  </section>
  <div id="strip" style="position:absolute;left:72px;right:0;bottom:40px;height:90px;text-align:center">${Array.from({ length: 8 }, () => '<i class="thumb" style="display:inline-block;width:112px;height:62px;margin:14px 9px;background:#0b0f4a"></i>').join("")}</div>
  <footer id="foot" style="position:absolute;left:0;right:0;bottom:0;height:40px">Notes Timer 64%</footer>
</div></body></html>`;
// a stand-in for Canva's editor: top bar, side panel, a scrolling grey workspace with a white page in it
const CANVA_PAGE = `<!doctype html><html><body style="margin:0;background:#fff;font:14px sans-serif">
<div id="bar" style="position:fixed;inset:0 0 auto;height:56px;background:#7d2ae8"></div>
<div id="side" style="position:fixed;left:0;top:56px;bottom:0;width:300px;background:#fff">Elements</div>
<div id="shell" style="position:fixed;left:300px;right:0;top:56px;bottom:0;background:#ebecf0">
  <div id="ws" style="position:absolute;inset:0;overflow:auto;background:#ebecf0"><div id="wrap" style="min-height:100%;background:#ebecf0;padding:40px 0">
    <div id="page" style="width:560px;height:400px;margin:0 auto;background:#fff"><p contenteditable="true" style="margin:40px">Season's greetings</p></div>
  </div></div></div></body></html>`;

// a stand-in for Google Docs (print layout): the editor area with a white page in it
const GDOCS = `<!doctype html><html><body style="margin:0;background:#f9fbfd">
<div style="position:fixed;inset:0 0 auto;height:110px;background:#f9fbfd" role="toolbar"></div>
<div id="docs-editor-container" style="position:fixed;left:0;right:0;top:110px;bottom:0"><div id="docs-editor" style="position:absolute;inset:0">
  <div class="kix-appview-editor" style="position:absolute;inset:0;overflow:auto;background-color:rgb(249,251,253)">
    <div class="kix-page-paginated" style="position:relative;width:816px;height:1056px;margin:20px auto;background:#fff"></div>
  </div></div></div></body></html>`;

test("the ready-made Word documents for both themes are intact", async () => {
  for (const [id, name] of [["christmas", "Christmas Eve"], ["snowypines", "Snowy Pines"]]) {
    const i = await H.WT.inspect(new Uint8Array(fs.readFileSync(path.join(ROOT, "documents", name + ".docx"))));
    assert.equal(i.status, "intact", name + ": " + JSON.stringify(i.problems)); assert.equal(i.theme.id, id);
  }
});

test("in the real extension: Christmas scenes snow, carols play in one place, the word trail, and Canva", { skip: !chromium && "playwright not installed", timeout: 180000 }, async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "wt-xm-"));
  const ctx = await chromium.launchPersistentContext(dir, { headless: false, args: ["--headless=new", `--disable-extensions-except=${EXT}`, `--load-extension=${EXT}`] });
  try {
    await ctx.route("https://min3scon.github.io/**", (r) => r.fulfill({ status: 404, body: "" }));
    await ctx.route("https://word-edit.officeapps.live.com/**", (r) => r.fulfill({ contentType: "text/html",
      body: '<!doctype html><html><body style="margin:0;background:#e6e6e6"><div id="canvas" style="position:absolute;inset:0;background:#e6e6e6"><div id="page" contenteditable="true" style="width:600px;height:800px;margin:40px auto;background:#fff">Hello</div></div></body></html>' }));
    await ctx.route("https://docs.google.com/**", (r) => r.fulfill({ contentType: "text/html", body: GDOCS }));
    await ctx.route("https://www.canva.com/**", (r) => r.fulfill({ contentType: "text/html", body: new URL(r.request().url()).pathname == "/" ? CANVA_HOME(CANVA_NOSCROLL)
      : /reallight/i.test(r.request().url()) ? CANVA_REAL("#f8f8fa") : /realdark/i.test(r.request().url()) ? CANVA_REAL("#18191b")
      : /noscroll/i.test(r.request().url()) ? CANVA_NOSCROLL : /layer/i.test(r.request().url()) ? CANVA_LAYER : CANVA_PAGE }));
    let [sw] = ctx.serviceWorkers(); if (!sw) sw = await ctx.waitForEvent("serviceworker");

    for (const id of XMAS) {
      await sw.evaluate((t) => chrome.storage.sync.set({ theme: t, on: true, motion: "on", sparks: true, docs: {}, music: false }), id);
      const pg = await ctx.newPage();
      await pg.goto(WORD);
      await pg.waitForSelector(`#ww-bg[data-scene="${id}"]`, { state: "attached", timeout: 15000 });
      await pg.waitForFunction(() => [...document.querySelectorAll("#ww-bg>i")].filter((i) => i.getAnimations().length).length === 3, null, { timeout: 10000 });
      const layers = await pg.evaluate(() => [...document.querySelectorAll("#ww-bg>i")].map((i) => ({ names: i.getAnimations().map((a) => a.animationName), area: i.offsetWidth * i.offsetHeight / (innerWidth * innerHeight) })));
      assert.deepEqual(layers.flatMap((l) => l.names).sort(), ["xs-26", "xs-48", "xs-90"], id + ": only the snow moves");
      assert.ok(layers.every((l) => l.area < 2.4), id + ": no layer is heavy");
      await pg.screenshot({ path: path.join(H.OUT, `${id}-word.png`) });
      // typing leaves a trail of festive words
      await pg.click("#page"); await pg.keyboard.type("ab");
      await pg.waitForSelector("#ww-fx[data-fx=xmas]", { state: "attached", timeout: 5000 });
      assert.ok((await pg.$$eval("#ww-fx>b", (b) => b.map((x) => x.textContent))).includes("jingle"));
      await pg.close();
    }

    // Google Docs: the scene shows around the page
    await sw.evaluate(() => chrome.storage.sync.set({ theme: "snowypines", docs: {} }));
    const g = await ctx.newPage(); await g.setViewportSize({ width: 1280, height: 800 });
    await g.goto("https://docs.google.com/document/d/xmasdoc/edit");
    await g.waitForSelector('#ww-bg[data-scene="snowypines"]', { state: "attached", timeout: 15000 });
    await g.waitForSelector(".kix-page-paginated[data-ww-page]", { state: "attached", timeout: 10000 });
    assert.ok(await g.evaluate(() => document.querySelector(".kix-appview-editor").hasAttribute("data-ww-clear")), "Docs' grey surround is see-through");
    await g.screenshot({ path: path.join(H.OUT, "snowypines-gdocs.png") });
    await g.close();
    await sw.evaluate(() => chrome.storage.sync.set({ theme: "christmas", docs: {} }));

    // music: off until turned on; then plays in the tab you last clicked in, and only there
    const a = await ctx.newPage(); await a.goto(WORD);
    await a.waitForSelector("#ww-bg", { state: "attached", timeout: 15000 });
    await a.click("#page");
    await sw.evaluate(() => chrome.storage.sync.set({ music: true }));
    await a.waitForTimeout(400); await a.click("#page");
    const owner = async () => (await sw.evaluate(() => chrome.storage.session.get("musicAt"))).musicAt;
    let o; for (let i = 0; i < 30 && !(o = await owner()); i++) await a.waitForTimeout(100);
    assert.ok(o, "the tab clicked in holds the music");
    const b = await ctx.newPage(); await b.goto(WORD.replace("files%2F2", "files%2F3"));
    await b.waitForSelector("#ww-bg", { state: "attached", timeout: 15000 });
    await b.click("#page");
    let o2; for (let i = 0; i < 30 && ((o2 = await owner()) || {}).tab == o.tab; i++) await b.waitForTimeout(100);
    assert.notEqual(o2.tab, o.tab, "clicking in another tab moves the music there");
    await a.close(); await b.close();
    await sw.evaluate(() => chrome.storage.sync.set({ music: false }));

    // Canva: the scene sits behind the workspace only; the page keeps its white and gets the glow; the bars and side panel keep their colour
    await sw.evaluate(() => chrome.storage.sync.set({ theme: "christmas", docs: {} }));
    const c = await ctx.newPage(); await c.setViewportSize({ width: 1280, height: 800 });
    await c.goto(CANVA);
    await c.waitForSelector('#ww-bg[data-scene="christmas"]', { state: "attached", timeout: 15000 });
    await c.waitForSelector("#page[data-ww-page]", { state: "attached", timeout: 10000 });
    const r = await c.evaluate(() => {
      const bg = document.getElementById("ww-bg").getBoundingClientRect(), col = (s) => getComputedStyle(document.querySelector(s)).backgroundColor;
      return { box: [bg.left, bg.top, bg.width, bg.height], ws: document.getElementById("ws").hasAttribute("data-ww-clear"), wrap: document.getElementById("wrap").hasAttribute("data-ww-clear"),
        shell: document.getElementById("shell").hasAttribute("data-ww-clear"), page: col("#page"), side: col("#side"), bar: col("#bar") };
    });
    assert.deepEqual([r.box[0], r.box[1], r.box[3]], [300, 56, 744], "scene covers the workspace");
    assert.ok(r.box[2] >= 960 && r.box[2] <= 980, "as wide as the workspace (its scrollbar may stay outside): " + r.box[2]);
    assert.ok(r.ws && r.wrap && r.shell, "workspace and its wrappers see-through");
    assert.equal(r.page, "rgb(255, 255, 255)"); assert.equal(r.side, "rgb(255, 255, 255)"); assert.equal(r.bar, "rgb(125, 42, 232)");
    await c.screenshot({ path: path.join(H.OUT, "christmas-canva.png") });
    await c.close();

    // Canva with no native scrolling, dark, a page made of pictures: the scene goes behind the workspace, the page keeps its colour
    const checkDark = async (pg, label) => {
      await pg.waitForSelector('#ww-bg[data-scene="christmas"]', { state: "attached", timeout: 15000 });
      await pg.waitForSelector("#page[data-ww-page]", { state: "attached", timeout: 10000 });
      const d = await pg.evaluate(() => {
        const bg = document.getElementById("ww-bg").getBoundingClientRect(), has = (s) => document.querySelector(s).hasAttribute("data-ww-clear"), col = (s) => getComputedStyle(document.querySelector(s)).backgroundColor;
        return { box: [bg.left, bg.top, bg.width, bg.height], ws: has("#ws"), root: has("#root"), page: col("#page"), panel: col("#panel"), bar: col("#bar"), foot: col("#foot"), redBox: has("#page>div"),
          base: getComputedStyle(document.documentElement).backgroundColor };
      });
      assert.ok(d.root, label + ": the app's full-window frame is see-through too (it would hide the scene)");
      assert.equal(d.base, "rgb(24, 25, 27)", label + ": the frame's colour is painted behind the bars and panels");
      assert.deepEqual(d.box, [412, 56, 868, 696], label + ": scene covers the workspace");
      assert.ok(d.ws && !d.redBox, label + ": workspace see-through, the design's own boxes untouched");
      assert.equal(d.page, "rgb(253, 246, 227)"); assert.equal(d.panel, "rgb(30, 31, 33)"); assert.equal(d.bar, "rgb(37, 38, 39)"); assert.equal(d.foot, "rgb(37, 38, 39)");
    };
    const n = await ctx.newPage(); await n.setViewportSize({ width: 1280, height: 800 });
    await n.goto("https://www.canva.com/design/DAGnoscroll/edit");
    await checkDark(n, "no native scroll");
    await n.screenshot({ path: path.join(H.OUT, "christmas-canva-dark.png") });
    await n.close();

    // the grey as a layer behind the pages, and a panel of thumbnails that must not be taken for the workspace
    const ly = await ctx.newPage(); await ly.setViewportSize({ width: 1280, height: 800 });
    await ly.goto("https://www.canva.com/design/DAGlayer/edit");
    await ly.waitForSelector("#page[data-ww-page]", { state: "attached", timeout: 15000 });
    const L = await ly.evaluate(() => {
      const bg = document.getElementById("ww-bg").getBoundingClientRect(), has = (s) => document.querySelector(s).hasAttribute("data-ww-clear");
      return { box: [bg.left, bg.top, bg.width, bg.height], grey: has("#greyl"), root: has("#root"), panel: has("#panel"), thumbs: [...document.querySelectorAll(".thumb")].some((t) => t.hasAttribute("data-ww-clear") || t.hasAttribute("data-ww-page")),
        page: getComputedStyle(document.getElementById("page")).backgroundColor, base: getComputedStyle(document.documentElement).backgroundColor };
    });
    assert.deepEqual(L.box, [360, 56, 920, 744], "grey layer: scene covers the workspace");
    assert.ok(L.grey && L.root, "the grey layer and the frame are see-through");
    assert.ok(!L.panel && !L.thumbs, "the side panel and its thumbnails are left alone");
    assert.equal(L.page, "rgb(253, 246, 227)"); assert.equal(L.base, "rgb(240, 241, 245)");
    await ly.screenshot({ path: path.join(H.OUT, "christmas-canva-layer.png") });
    await ly.close();

    // as in the real editor, light and dark: the scene fills the area around the slide (not the rail or the page strip)
    for (const [mode, panel] of [["reallight", "rgb(248, 248, 250)"], ["realdark", "rgb(24, 25, 27)"]]) {
      const rp = await ctx.newPage(); await rp.setViewportSize({ width: 1919, height: 946 });
      await rp.goto(`https://www.canva.com/design/DAG${mode}/edit`);
      await rp.waitForSelector("#page[data-ww-page]", { state: "attached", timeout: 15000 });
      const R = await rp.evaluate(() => {
        const bg = document.getElementById("ww-bg").getBoundingClientRect(), has = (s) => document.querySelector(s).hasAttribute("data-ww-clear");
        return { box: [bg.left, bg.top, bg.width, bg.height], app: has("#app"), thumbs: [...document.querySelectorAll(".thumb")].some((t) => t.hasAttribute("data-ww-clear")),
          page: getComputedStyle(document.getElementById("page")).backgroundColor, tools: getComputedStyle(document.getElementById("tools")).backgroundColor,
          top: getComputedStyle(document.getElementById("top")).backgroundImage != "none", base: getComputedStyle(document.documentElement).backgroundColor };
      });
      const sw2 = await rp.evaluate(() => { const a = document.getElementById("area"); return a.offsetWidth - a.clientWidth; });
      assert.deepEqual([R.box[0], R.box[1], R.box[3]], [72, 58, 758], mode + ": scene fills the area around the slide");
      assert.ok(Math.abs(R.box[2] - 1847) <= sw2 + 1, mode + ": full width of that area " + R.box[2]);
      assert.ok(R.app && !R.thumbs, mode + ": the panel is see-through, the page strip's thumbnails aren't");
      assert.equal(R.page, "rgb(11, 15, 74)"); assert.equal(R.tools, "rgb(255, 255, 255)"); assert.ok(R.top);
      assert.equal(R.base, panel, mode + ": the rail and the strip keep the panel's colour");
      await rp.screenshot({ path: path.join(H.OUT, `christmas-canva-${mode}.png`) });
      await rp.close();
    }

    // opened from Canva's home page, then into a design without a page load
    const hm = await ctx.newPage(); await hm.setViewportSize({ width: 1280, height: 800 });
    await hm.goto("https://www.canva.com/");
    await hm.waitForTimeout(1500);
    assert.equal(await hm.$("#ww-bg"), null, "no scene on Canva's home page");
    await hm.click("#open");
    await checkDark(hm, "after moving into a design");
    await hm.close();
  } finally { await ctx.close(); }
});
