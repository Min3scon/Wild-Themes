// Wild Themes — theme music, made in the browser with Web Audio: no audio files, nothing to download, a few KB of code.
// Public-domain carols on a soft glockenspiel with an oom-pah bass and sleigh bells. A whole song is handed to the audio
// thread at once, so the script only wakes once a second to queue the next one; nothing runs per note or per frame.
// pause() suspends the audio thread (hidden tab), stop() closes it and frees everything.
// Used by the extension (content.js) and the website's theme preview (site.js).
(() => {
  const N = { C: 0, D: 2, E: 4, F: 5, G: 7, A: 9, B: 11 };
  const midi = (n) => 12 * (+n.slice(-1) + 1) + N[n[0]] + (n[1] == "#" ? 1 : n[1] == "b" ? -1 : 0);
  const hz = (m) => 440 * 2 ** ((m - 69) / 12);
  // melody: "note:beats" (R = rest); bass: one root per bar, played root then fifth; bar: beats per bar; pickup: beats before bar 1;
  // bells: sleigh bells on every beat (1) or on the first beat of each bar (0)
  const SONGS = {
    jingle: { title: "Jingle Bells", bpm: 168, bar: 4, pickup: 0, bells: 1,
      melody: "B4:1 B4:1 B4:2 B4:1 B4:1 B4:2 B4:1 D5:1 G4:1.5 A4:.5 B4:4 C5:1 C5:1 C5:1.5 C5:.5 C5:1 B4:1 B4:1 B4:.5 B4:.5 B4:1 A4:1 A4:1 B4:1 A4:2 D5:2 " +
        "B4:1 B4:1 B4:2 B4:1 B4:1 B4:2 B4:1 D5:1 G4:1.5 A4:.5 B4:4 C5:1 C5:1 C5:1.5 C5:.5 C5:1 B4:1 B4:1 B4:.5 B4:.5 D5:1 D5:1 C5:1 A4:1 G4:4",
      bass: "G2 G2 G2 G2 C3 G2 A2 D3 G2 G2 G2 G2 C3 G2 D3 G2" },
    wish: { title: "We Wish You a Merry Christmas", bpm: 152, bar: 3, pickup: 1, bells: 0,
      melody: "D4:1 G4:1 G4:.5 A4:.5 G4:.5 F#4:.5 E4:1 E4:1 E4:1 A4:1 A4:.5 B4:.5 A4:.5 G4:.5 F#4:1 D4:1 D4:1 B4:1 B4:.5 C5:.5 B4:.5 A4:.5 G4:1 E4:1 D4:.5 D4:.5 E4:1 A4:1 F#4:1 G4:3",
      bass: "G2 C3 A2 D3 B2 E3 D3 G2" },
    deck: { title: "Deck the Halls", bpm: 132, bar: 4, pickup: 0, bells: 1,
      melody: "D5:1.5 C5:.5 B4:1 A4:1 G4:1 A4:1 B4:1 G4:1 A4:.5 B4:.5 C5:.5 A4:.5 B4:1.5 A4:.5 G4:1 F#4:1 G4:2 " +
        "D5:1.5 C5:.5 B4:1 A4:1 G4:1 A4:1 B4:1 G4:1 A4:.5 B4:.5 C5:.5 A4:.5 B4:1.5 A4:.5 G4:1 F#4:1 G4:2 " +
        "A4:1.5 B4:.5 C5:1 A4:1 B4:1.5 C5:.5 D5:1 A4:1 B4:.5 C#5:.5 D5:1 E5:.5 F#5:.5 G5:1 F#5:1 E5:1 D5:2 " +
        "D5:1.5 C5:.5 B4:1 A4:1 G4:1 A4:1 B4:1 G4:1 E5:.5 E5:.5 E5:.5 E5:.5 D5:1.5 C5:.5 B4:1 A4:1 G4:2",
      bass: "G2 G2 D3 G2 G2 G2 D3 G2 D3 D3 A2 D3 G2 G2 C3 G2" },
  };
  const PLAYLISTS = { carols: ["jingle", "deck", "wish"] };

  // Every sound in one song: [time in beats, kind, midi note, length in beats]. Pure, so it can be checked without sound.
  function events(id) {
    const s = SONGS[id], out = [];
    let b = 0;
    for (const tok of s.melody.split(" ")) {
      const [n, d] = tok.split(":");
      if (n != "R") out.push([b, "mel", midi(n), +d]);
      b += +d;
    }
    s.bass.split(" ").forEach((n, i) => {
      const at = s.pickup + i * s.bar, r = midi(n);
      out.push([at, "bass", r, 1]);
      for (let k = s.bar == 4 ? 2 : 1; k < s.bar; k += s.bar == 4 ? 2 : 1) out.push([at + k, "bass", r + 7, 1]);
      for (let k = 0; k < s.bar; k += s.bells ? 1 : s.bar) out.push([at + k, "bell", 0, .25]);
    });
    return { beats: s.pickup + s.bass.split(" ").length * s.bar, events: out };
  }

  let ctx = null, master = null, noise = null, bellBus = null, timer = 0, at = 0, step = 0, list = null, name = "";

  function note(t, f, len) {                                       // glockenspiel: a pure tone and a short bright partial
    for (const [mul, amp, decay] of [[1, .3, Math.min(2.4, len + 1.1)], [2.76, .05, .35]]) {
      const o = ctx.createOscillator(), g = ctx.createGain();
      o.frequency.value = f * mul;
      g.gain.setValueAtTime(0, t); g.gain.linearRampToValueAtTime(amp, t + .006); g.gain.exponentialRampToValueAtTime(.0005, t + decay);
      o.connect(g).connect(master); o.start(t); o.stop(t + decay + .02);
    }
  }
  function bass(t, f, amp) {
    const o = ctx.createOscillator(), g = ctx.createGain();
    o.type = "triangle"; o.frequency.value = f;
    g.gain.setValueAtTime(0, t); g.gain.linearRampToValueAtTime(amp, t + .01); g.gain.exponentialRampToValueAtTime(.0005, t + .42);
    o.connect(g).connect(master); o.start(t); o.stop(t + .45);
  }
  function bell(t, amp) {                                           // sleigh bells: a burst of filtered noise
    const s = ctx.createBufferSource(), g = ctx.createGain();
    s.buffer = noise;
    g.gain.setValueAtTime(amp, t); g.gain.exponentialRampToValueAtTime(.0005, t + .14);
    s.connect(g).connect(bellBus); s.start(t, Math.random() * .1, .16);
  }
  function song(id, t0) {
    const s = SONGS[id], spb = 60 / s.bpm, e = events(id);
    for (const [b, kind, m, d] of e.events) {
      const t = t0 + b * spb;
      if (kind == "mel") note(t, hz(m), d * spb);
      else if (kind == "bass") bass(t, hz(m), (b - s.pickup) % s.bar ? .12 : .2);
      else bell(t, (b - s.pickup) % s.bar ? .035 : .06);
    }
    return t0 + e.beats * spb;
  }
  function queue() {
    if (!ctx || ctx.state == "closed") return;
    while (at < ctx.currentTime + 2) at = song(list[step++ % list.length], Math.max(at, ctx.currentTime + .1)) + .6;   // a short breath between songs
  }

  const API = {
    SONGS, PLAYLISTS, events,
    has: (id) => !!(PLAYLISTS[id] || SONGS[id]),
    get playing() { return name; },
    // Starts the theme's music. Browsers allow sound only after a click or key press on the page: call it from one, or
    // after one has happened (navigator.userActivation.hasBeenActive). volume: 0..1.
    play(id, volume = .5) {
      if (!API.has(id)) return false;
      if (name == id && ctx) { API.resume(); return true; }
      API.stop();
      const AC = self.AudioContext || self.webkitAudioContext;
      if (!AC) return false;
      ctx = new AC({ latencyHint: "playback" });
      master = ctx.createGain();
      master.gain.setValueAtTime(0, ctx.currentTime); master.gain.linearRampToValueAtTime(volume, ctx.currentTime + .6);
      master.connect(ctx.destination);
      noise = ctx.createBuffer(1, ctx.sampleRate * .3 | 0, ctx.sampleRate);
      const d = noise.getChannelData(0); for (let i = 0; i < d.length; i++) d[i] = Math.random() * 2 - 1;
      bellBus = ctx.createBiquadFilter(); bellBus.type = "highpass"; bellBus.frequency.value = 6500; bellBus.connect(master);
      list = PLAYLISTS[id] || [id]; step = 0; at = 0; name = id;
      ctx.resume().catch(() => {});
      queue();
      timer = setInterval(queue, 1000);
      return true;
    },
    pause() { if (ctx && ctx.state == "running") ctx.suspend().catch(() => {}); },
    resume() { if (ctx && ctx.state == "suspended") ctx.resume().catch(() => {}); },
    stop() {
      clearInterval(timer); timer = 0; name = "";
      if (!ctx) return;
      const c = ctx, m = master; ctx = master = noise = bellBus = null;
      try { m.gain.cancelScheduledValues(c.currentTime); m.gain.setTargetAtTime(0, c.currentTime, .05); } catch (_) { /* already closed */ }
      setTimeout(() => c.close().catch(() => {}), 250);
    },
  };
  self.WWMusic = API;
})();
