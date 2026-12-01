// Wild Themes — theme catalogue (shared by the in-Word renderer, popup, options page and file tool).
// mode: dark|light (backdrop brightness). fx: particles thrown from the cursor while typing ("xmas": a trail of festive words).
// music: a tune in lib/music.js the theme can play (off unless you turn it on).
// text: the theme repeats a text you choose (the extension's popup, "myText"); this is the text until you do. fx "text": sparks are its letters.
// doc: palette and fonts written into Word files; dk1/dk2/accent1/accent2 are dark enough to read on the light panel.
// secret: hidden (locked, greyed out, no preview) until it is found by typing; "secret" comes first so lists that read only
// entries starting with "name" (the desktop app's tray menu) skip it too.
self.WW_THEMES = {
  "synthwave": {
    "name": "Synthwave Sunset",
    "emoji": "🌇",
    "mode": "dark",
    "blurb": "Neon sun over an endless grid",
    "accent": "#ff2bd6",
    "accent2": "#21e6ff",
    "fx": "neon",
    "doc": {
      "dk1": "1D0B2E",
      "dk2": "3B0A57",
      "lt2": "F4ECFF",
      "accent1": "B0127F",
      "accent2": "0A6F88",
      "accent3": "FF2BD6",
      "accent4": "21E6FF",
      "accent5": "FFB31A",
      "accent6": "6B2FBF",
      "major": "Arial Black",
      "minor": "Trebuchet MS",
      "panel": "#fbf7ff"
    }
  },
  "aurora": {
    "name": "Northern Lights",
    "emoji": "🌠",
    "mode": "dark",
    "blurb": "Ribbons of light over a still lake",
    "accent": "#4dffb5",
    "accent2": "#a56bff",
    "fx": "dot",
    "doc": {
      "dk1": "0B1E2B",
      "dk2": "0D3346",
      "lt2": "E6F7F2",
      "accent1": "0C7A5C",
      "accent2": "6A3FBF",
      "accent3": "19FF9C",
      "accent4": "00D1FF",
      "accent5": "A259FF",
      "accent6": "FF4FD8",
      "major": "Georgia",
      "minor": "Aptos",
      "panel": "#f4fbf9"
    }
  },
  "galaxy": {
    "name": "Warp Speed",
    "emoji": "🚀",
    "mode": "dark",
    "blurb": "Stars streak past through a nebula",
    "accent": "#a98bff",
    "accent2": "#56c8ff",
    "fx": "star",
    "doc": {
      "dk1": "140F2B",
      "dk2": "2A1F5C",
      "lt2": "EEEBFF",
      "accent1": "5B3CC4",
      "accent2": "2A6FB0",
      "accent3": "A98BFF",
      "accent4": "56C8FF",
      "accent5": "FF3FB4",
      "accent6": "00B3A4",
      "major": "Century Gothic",
      "minor": "Aptos",
      "panel": "#f8f7ff"
    }
  },
  "nebula": {
    "name": "Deep Nebula",
    "emoji": "🌌",
    "mode": "dark",
    "blurb": "Glowing gas clouds and distant suns",
    "accent": "#8b9cff",
    "accent2": "#ff7ab6",
    "fx": "star",
    "doc": {
      "dk1": "15122E",
      "dk2": "2A2160",
      "lt2": "EFEBFF",
      "accent1": "5B3CC4",
      "accent2": "B0306E",
      "accent3": "8B9CFF",
      "accent4": "FF7AB6",
      "accent5": "FFC07A",
      "accent6": "4FD1C5",
      "major": "Century Gothic",
      "minor": "Aptos",
      "panel": "#f8f6ff"
    }
  },
  "matrix": {
    "name": "Digital Rain",
    "emoji": "🟩",
    "mode": "dark",
    "blurb": "Green code pours down the screen",
    "accent": "#39ff14",
    "accent2": "#00c46a",
    "fx": "glyph",
    "doc": {
      "dk1": "0B1F10",
      "dk2": "0D3B1A",
      "lt2": "EAF7EC",
      "accent1": "0B7A2F",
      "accent2": "2F5D3A",
      "accent3": "39FF14",
      "accent4": "00C46A",
      "accent5": "7DFF9A",
      "accent6": "145C2C",
      "major": "Consolas",
      "minor": "Aptos",
      "panel": "#f5fbf6"
    }
  },
  "lava": {
    "name": "Lava Lamp",
    "emoji": "🌋",
    "mode": "dark",
    "blurb": "Slow, glowing blobs drift and merge",
    "accent": "#ff5a1f",
    "accent2": "#ff2e7e",
    "fx": "ember",
    "doc": {
      "dk1": "2A0A12",
      "dk2": "4A0E2A",
      "lt2": "FFEDE5",
      "accent1": "C2410C",
      "accent2": "9D174D",
      "accent3": "FF7A1A",
      "accent4": "FF2E7E",
      "accent5": "FFC23D",
      "accent6": "6D28D9",
      "major": "Rockwell",
      "minor": "Aptos",
      "panel": "#fff7f2"
    }
  },
  "embers": {
    "name": "Campfire",
    "emoji": "🔥",
    "mode": "dark",
    "blurb": "Warm glow and rising embers",
    "accent": "#ff8a1f",
    "accent2": "#ffc94a",
    "fx": "ember",
    "doc": {
      "dk1": "2A140C",
      "dk2": "4A1D0E",
      "lt2": "FFF0E4",
      "accent1": "B23A0E",
      "accent2": "7A2E12",
      "accent3": "FF8A1F",
      "accent4": "FFC94A",
      "accent5": "E2522B",
      "accent6": "5C2A1A",
      "major": "Cambria",
      "minor": "Calibri",
      "panel": "#fff8f2"
    }
  },
  "fireflies": {
    "name": "Firefly Forest",
    "emoji": "✨",
    "mode": "dark",
    "blurb": "Fireflies drift through misty pines",
    "accent": "#d9f25b",
    "accent2": "#7fe0a0",
    "fx": "dot",
    "doc": {
      "dk1": "0E2420",
      "dk2": "17423A",
      "lt2": "EAF6EF",
      "accent1": "2F7D32",
      "accent2": "8A5A00",
      "accent3": "D9F25B",
      "accent4": "7FE0A0",
      "accent5": "F2C14E",
      "accent6": "3E8E7E",
      "major": "Garamond",
      "minor": "Aptos",
      "panel": "#f4fbf6"
    }
  },
  "rain": {
    "name": "Rainy City",
    "emoji": "🌧️",
    "mode": "dark",
    "blurb": "City lights through a wet window",
    "accent": "#5b8cff",
    "accent2": "#ff9a3c",
    "fx": "drop",
    "doc": {
      "dk1": "141B2D",
      "dk2": "26304F",
      "lt2": "ECEFF8",
      "accent1": "3B4FB8",
      "accent2": "A43A5C",
      "accent3": "FF9A3C",
      "accent4": "5B8CFF",
      "accent5": "FF5A7A",
      "accent6": "8E9AB8",
      "major": "Trebuchet MS",
      "minor": "Aptos",
      "panel": "#f5f7fc"
    }
  },
  "winter": {
    "name": "Snow Globe",
    "emoji": "❄️",
    "mode": "dark",
    "blurb": "Moonlit snowfall over the pines",
    "accent": "#9fd8ff",
    "accent2": "#ffffff",
    "fx": "snow",
    "doc": {
      "dk1": "0F1D33",
      "dk2": "1B365D",
      "lt2": "EAF2FF",
      "accent1": "1F5FA8",
      "accent2": "4A6C8F",
      "accent3": "9FD8FF",
      "accent4": "C9E4FF",
      "accent5": "6F93C4",
      "accent6": "B03A48",
      "major": "Georgia",
      "minor": "Aptos",
      "panel": "#f6f9ff"
    }
  },
  "crt": {
    "name": "Amber Terminal",
    "emoji": "📟",
    "mode": "dark",
    "blurb": "1983 phosphor monitor, scanlines",
    "accent": "#ffb000",
    "accent2": "#ff7a00",
    "fx": "glyph",
    "doc": {
      "dk1": "2A1700",
      "dk2": "4A2A00",
      "lt2": "FFF2DC",
      "accent1": "A65F00",
      "accent2": "7A4500",
      "accent3": "FFB000",
      "accent4": "FF7A00",
      "accent5": "FFD27A",
      "accent6": "5C3A00",
      "major": "Courier New",
      "minor": "Consolas",
      "panel": "#fff9ef"
    }
  },
  "plasma": {
    "name": "Liquid Opal",
    "emoji": "💎",
    "mode": "dark",
    "blurb": "Iridescent colour flowing slowly",
    "accent": "#c084fc",
    "accent2": "#22d3ee",
    "fx": "neon",
    "doc": {
      "dk1": "1A1530",
      "dk2": "322766",
      "lt2": "F1EDFF",
      "accent1": "6D28D9",
      "accent2": "0E7490",
      "accent3": "C084FC",
      "accent4": "22D3EE",
      "accent5": "F472B6",
      "accent6": "FACC15",
      "major": "Century Gothic",
      "minor": "Aptos",
      "panel": "#f8f5ff"
    }
  },
  "goldenhour": {
    "name": "Golden Hour",
    "emoji": "🌅",
    "mode": "light",
    "blurb": "Soft clouds in a warm evening sky",
    "accent": "#f28c5a",
    "accent2": "#8fb3f0",
    "fx": "dot",
    "doc": {
      "dk1": "3A2418",
      "dk2": "5C3420",
      "lt2": "FFF3E6",
      "accent1": "B4531A",
      "accent2": "8C3B4A",
      "accent3": "FFB66B",
      "accent4": "F28C8C",
      "accent5": "8FB3F0",
      "accent6": "C9A227",
      "major": "Georgia",
      "minor": "Aptos",
      "panel": "#fffaf3"
    }
  },
  "sakura": {
    "name": "Cherry Blossom",
    "emoji": "🌸",
    "mode": "light",
    "blurb": "Petals drift past a distant peak",
    "accent": "#e2457c",
    "accent2": "#ff9ec0",
    "fx": "petal",
    "doc": {
      "dk1": "3A1F2B",
      "dk2": "6B2C48",
      "lt2": "FFEFF5",
      "accent1": "B8305F",
      "accent2": "7A4B62",
      "accent3": "FF9EC0",
      "accent4": "F77FA8",
      "accent5": "8FBF7F",
      "accent6": "5C3A2E",
      "major": "Georgia",
      "minor": "Aptos",
      "panel": "#fffafc"
    }
  },
  "vaporwave": {
    "name": "Memphis Vapor",
    "emoji": "🔺",
    "mode": "light",
    "blurb": "Pastel gradients and '90s shapes",
    "accent": "#ff4fb8",
    "accent2": "#00b3b3",
    "fx": "shape",
    "doc": {
      "dk1": "2B1B3D",
      "dk2": "4B2C6B",
      "lt2": "F8EEFF",
      "accent1": "C2187F",
      "accent2": "00807F",
      "accent3": "FF71CE",
      "accent4": "01CDFE",
      "accent5": "B967FF",
      "accent6": "FFC400",
      "major": "Arial Black",
      "minor": "Verdana",
      "panel": "#fffaff"
    }
  },
  "party": {
    "name": "Disco Party",
    "emoji": "🪩",
    "mode": "light",
    "blurb": "Spinning rainbow, beams and confetti",
    "accent": "#ff3d7f",
    "accent2": "#3d8bff",
    "fx": "confetti",
    "doc": {
      "dk1": "1F1A2E",
      "dk2": "3A2A66",
      "lt2": "FFF6E8",
      "accent1": "D6195E",
      "accent2": "1F5FD6",
      "accent3": "FFBE0B",
      "accent4": "06D6A0",
      "accent5": "8338EC",
      "accent6": "FB5607",
      "major": "Comic Sans MS",
      "minor": "Aptos",
      "panel": "#fffef8"
    }
  },
  "ocean": {
    "name": "Under the Sea",
    "emoji": "🐠",
    "mode": "light",
    "blurb": "Rippling light, bubbles and fish",
    "accent": "#0096c7",
    "accent2": "#ff8c42",
    "fx": "bubble",
    "doc": {
      "dk1": "0C2A3A",
      "dk2": "0F4A63",
      "lt2": "E3F7FC",
      "accent1": "00739A",
      "accent2": "B5501A",
      "accent3": "4FD1E8",
      "accent4": "FF8C42",
      "accent5": "06AED5",
      "accent6": "2E7D32",
      "major": "Trebuchet MS",
      "minor": "Aptos",
      "panel": "#f7feff"
    }
  },
  "mint": {
    "name": "Mint Waves",
    "emoji": "🌿",
    "mode": "light",
    "blurb": "Calm layered waves in fresh colours",
    "accent": "#14b8a6",
    "accent2": "#fdba74",
    "fx": "bubble",
    "doc": {
      "dk1": "123B35",
      "dk2": "1E5A50",
      "lt2": "E8F8F2",
      "accent1": "0F766E",
      "accent2": "B45309",
      "accent3": "5EEAD4",
      "accent4": "A7F3D0",
      "accent5": "FDBA74",
      "accent6": "14B8A6",
      "major": "Trebuchet MS",
      "minor": "Aptos",
      "panel": "#f5fffb"
    }
  },
  "larpcoder": {
    "name": "LARP Coder",
    "emoji": "⌨️",
    "mode": "dark",
    "blurb": "larpcoder, larpcoder, larpcoder… scrolling forever",
    "accent": "#7c5cff",
    "accent2": "#00e5ff",
    "fx": "glyph",
    "doc": {
      "dk1": "0E0B1F",
      "dk2": "241A5A",
      "lt2": "F1EEFF",
      "accent1": "5B3CE0",
      "accent2": "0A7C93",
      "accent3": "7C5CFF",
      "accent4": "00E5FF",
      "accent5": "FF4D8D",
      "accent6": "39FF9A",
      "major": "Consolas",
      "minor": "Aptos",
      "panel": "#faf8ff"
    }
  },
  "mexocoder": {
    "name": "MexoCoder",
    "emoji": "🌮",
    "mode": "dark",
    "blurb": "Fiesta night: papel picado, marigold and mexocoder on repeat",
    "accent": "#ff2e9a",
    "accent2": "#ffb02e",
    "fx": "confetti",
    "doc": {
      "dk1": "2A0F1F",
      "dk2": "5C1A3A",
      "lt2": "FFF4E6",
      "accent1": "C2185B",
      "accent2": "00796B",
      "accent3": "FF2E9A",
      "accent4": "FFB02E",
      "accent5": "00C2B0",
      "accent6": "D62828",
      "major": "Georgia",
      "minor": "Aptos",
      "panel": "#fffaf2"
    }
  },
  "yourwords": {
    "name": "Your Words",
    "emoji": "✍️",
    "mode": "dark",
    "blurb": "Your own text, repeated and scrolling forever. Type it in the extension",
    "accent": "#ff5fa2",
    "accent2": "#62e4ff",
    "fx": "text",
    "text": "your words",
    "doc": {
      "dk1": "1A0B22",
      "dk2": "3D1450",
      "lt2": "FBEFFF",
      "accent1": "B0186A",
      "accent2": "0B6E8C",
      "accent3": "FF5FA2",
      "accent4": "62E4FF",
      "accent5": "FFB86B",
      "accent6": "B98BFF",
      "major": "Consolas",
      "minor": "Aptos",
      "panel": "#fdf8ff"
    }
  },
  "christmas": {
    "name": "Christmas Eve",
    "emoji": "🎄",
    "mode": "dark",
    "blurb": "Snow past an arched window: garland, candles and a great lit tree in the square, with carols",
    "accent": "#d6455d",
    "accent2": "#e8b84a",
    "fx": "xmas",
    "music": "carols",
    "doc": {
      "dk1": "2A0D17",
      "dk2": "0F3D2A",
      "lt2": "FFF7EC",
      "accent1": "8E1B33",
      "accent2": "1F5C3E",
      "accent3": "D6455D",
      "accent4": "E8B84A",
      "accent5": "1F4E8C",
      "accent6": "6B4226",
      "major": "Georgia",
      "minor": "Aptos",
      "panel": "#fffaf3"
    }
  },
  "snowypines": {
    "name": "Snowy Pines",
    "emoji": "🌲",
    "mode": "light",
    "blurb": "A misty watercolour forest strung with golden lights, snow falling, with carols",
    "accent": "#2b7060",
    "accent2": "#e6b422",
    "fx": "xmas",
    "music": "carols",
    "doc": {
      "dk1": "153F35",
      "dk2": "1F5A4C",
      "lt2": "EEF6F2",
      "accent1": "1F5A4C",
      "accent2": "8A6A10",
      "accent3": "2B7060",
      "accent4": "E6B422",
      "accent5": "6FA596",
      "accent6": "B3202C",
      "major": "Georgia",
      "minor": "Aptos",
      "panel": "#fbfdfc"
    }
  },
  "legendary": {
    "secret": true,
    "name": "Legendary",
    "emoji": "👑",
    "mode": "dark",
    "blurb": "Secret theme: molten gold, holographic light. Found by typing",
    "accent": "#ffd23f",
    "accent2": "#b388ff",
    "fx": "star",
    "doc": {
      "dk1": "1F1806",
      "dk2": "4A3A10",
      "lt2": "FFF8E1",
      "accent1": "A67C00",
      "accent2": "6A1B9A",
      "accent3": "FFD23F",
      "accent4": "B388FF",
      "accent5": "26C6DA",
      "accent6": "E65100",
      "major": "Garamond",
      "minor": "Aptos",
      "panel": "#fffbf0"
    }
  }
};

// Themes that repeat your own text ("text" above): the text cleaned up, and the CSS variables their scene reads. Spaces become
// non-breaking so a phrase never splits across two rows (every row is then the same and the rows loop with no seam), and the
// length is counted in characters so each layer moves by whole phrases. Shared by the extension, its popup and the website.
self.WWText = {
  MAX: 40,
  clean: (s, fallback) => {
    const c = [...String(s || "").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/\s+/g, " ").trim()].slice(0, 40).join("").trim();
    return c || fallback || "";
  },
  vars: (s) => {
    const p = [...s.replace(/ /g, " ")], n = p.length + 1, reps = Math.ceil(9000 / n);
    const one = p.join("").replace(/\\/g, "\\\\").replace(/"/g, '\\"');
    return { "--yw-text": `"${Array(reps).fill(one).join(" ")}"`, "--yw-len": String(n) };
  },
};
