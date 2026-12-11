#!/usr/bin/env node
"use strict";

// Writes real OOXML theme colors and theme name into a pptxgenjs-generated .pptx,
// catches scheme-color leaks in hex-only fields and invalid dash styles, repairs
// pptxgenjs's <c:crossesAt val="autoZero"/> fault, and strips folder ZIP entries.

const fs = require("fs");
const path = require("path");

function loadJSZip() {
  const candidates = [
    path.resolve(__dirname, "..", "..", "node_modules"),
    path.resolve(__dirname, "..", "..", "..", "pptx", "node_modules"),
  ];
  for (const dir of candidates) {
    try {
      return require(require.resolve("jszip", { paths: [dir] }));
    } catch {
      // try next candidate
    }
  }
  try {
    return require(require.resolve("jszip", { paths: [require.resolve("pptxgenjs")] }));
  } catch {
    throw new Error(
      `jszip/pptxgenjs not found from ${__filename}. Run "npm install" in skills/pptx_skill/. Nothing was changed.`
    );
  }
}

const SLOTS = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
];

const DASHES = [
  "solid",
  "dot",
  "dash",
  "lgDash",
  "dashDot",
  "lgDashDot",
  "lgDashDotDot",
  "sysDash",
  "sysDot",
  "sysDashDot",
  "sysDashDotDot",
];

const shown = (s) =>
  JSON.stringify(String(s).slice(0, 80)).replace(
    /[\p{C}\u2028\u2029]/gu,
    (c) => "\\u{" + c.codePointAt(0).toString(16) + "}"
  );

function normalizeHex(val, slotName) {
  const cleaned = String(val || "").replace(/^#/, "").trim();
  if (!/^[0-9A-Fa-f]{6}$/.test(cleaned)) {
    throw new Error(
      `theme.colors.${slotName} is ${JSON.stringify(val)}; expected 6 hex digits (slots: ${SLOTS.join(" ")}). Nothing was changed.`
    );
  }
  return cleaned.toUpperCase();
}

function themeXml(xml, theme) {
  if (!theme || !theme.name) {
    throw new Error("theme.name is required. Nothing was changed.");
  }
  const name = String(theme.name)
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
  const colors = theme.colors || theme;
  const scheme =
    `<a:clrScheme name="${name}">` +
    SLOTS.map((k) => `<a:${k}><a:srgbClr val="${normalizeHex(colors[k], k)}"/></a:${k}>`).join("") +
    "</a:clrScheme>";
  const out = xml
    .replace(/<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/, () => scheme)
    .replace(/(<a:(?:theme|fontScheme)\b[^>]*?\bname=")[^"]*"/g, (_, head) => `${head}${name}"`);
  if (!out.includes(scheme)) {
    throw new Error(
      "ppt/theme/theme1.xml has no <a:clrScheme> to replace; expected a pptxgenjs theme part. Nothing was changed."
    );
  }
  return out;
}

async function applyTheme(deckPath, theme, outPath = deckPath) {
  const JSZip = loadJSZip();
  const zip = await JSZip.loadAsync(fs.readFileSync(deckPath));
  const part = "ppt/theme/theme1.xml";
  if (!zip.file(part)) {
    throw new Error(`${deckPath} has no ${part}. Nothing was changed.`);
  }
  zip.file(part, themeXml(await zip.file(part).async("string"), theme));

  for (const name of Object.keys(zip.files)) {
    if (!name.endsWith(".xml")) continue;
    const xml = await zip.file(name).async("string");
    const bad = xml.match(/<a:srgbClr val="((?![0-9A-Fa-f]{6}")[^"]*)"/);
    if (bad) {
      throw new Error(
        `${shown(name)} has <a:srgbClr val=${shown(bad[1])}> (not 6 hex digits). ` +
          `A scheme color was likely passed to a hex-only option (valGridLine.color, catGridLine.color, shadow.color, or chartColors/invertedColors on a single-series bar chart). Nothing was changed.`
      );
    }

    const dash = [...xml.matchAll(/<a:prstDash val="([^"]*)"/g)].find(
      (m) => !DASHES.includes(m[1].trim())
    );
    if (dash) {
      throw new Error(
        `${shown(name)} has invalid <a:prstDash val=${shown(dash[1])}>. Valid values: ${DASHES.join(" ")}. Nothing was changed.`
      );
    }

    if (xml.includes('<c:crossesAt val="autoZero"/>')) {
      zip.file(name, xml.replaceAll('<c:crossesAt val="autoZero"/>', '<c:crosses val="autoZero"/>'));
    }
  }

  // Strip directory-only entries written by pptxgenjs so cloud viewers and validators stay clean.
  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir) delete zip.files[name];
  }

  fs.writeFileSync(
    outPath,
    await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" })
  );
}

module.exports = { applyTheme, SLOTS, DASHES };

if (require.main === module) {
  const [deck, themeFile, out] = process.argv.slice(2);
  if (!deck || !themeFile) {
    console.error("usage: node apply_theme.js deck.pptx theme.json [out.pptx]");
    process.exit(2);
  }
  let theme;
  try {
    theme = JSON.parse(fs.readFileSync(themeFile, "utf8"));
  } catch (e) {
    console.error(`Error: cannot read ${themeFile} as JSON (${e.message}). Nothing was changed.`);
    process.exit(1);
  }
  applyTheme(deck, theme, out || deck).then(
    () => console.log(`Theme written to ${out || deck}`),
    (e) => {
      console.error(`Error: ${e.message}`);
      process.exit(1);
    }
  );
}
