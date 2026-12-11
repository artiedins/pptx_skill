#!/usr/bin/env node
"use strict";

// High-craft pptxgenjs deck builder toolkit: curated palettes, structured slide layouts,
// anti-slop visual components, icon rendering, decluttered native charts, and automatic
// OOXML theme injection on save().

const fs = require("fs");
const path = require("path");
const Module = require("module");

const SKILL_ROOT = path.resolve(__dirname, "..", "..");
const EXTRA_NODE_PATHS = [
  path.join(SKILL_ROOT, "node_modules"),
  path.resolve(SKILL_ROOT, "..", "pptx", "node_modules"),
];
process.env.NODE_PATH = [process.env.NODE_PATH, ...EXTRA_NODE_PATHS].filter(Boolean).join(path.delimiter);
Module._initPaths();

const pptxgen = require("pptxgenjs");
const { applyTheme } = require("./apply_theme.js");

let _react = null;
let _reactDomServer = null;
let _sharp = null;

function loadIconDeps() {
  if (!_react) {
    _react = require("react");
    _reactDomServer = require("react-dom/server");
    _sharp = require("sharp");
  }
  return { React: _react, ReactDOMServer: _reactDomServer, sharp: _sharp };
}

const NBH = "\u2011";
const ENDASH = "\u2013";

const SAFE_FONTS = [
  "Arial",
  "Calibri",
  "Cambria",
  "Times New Roman",
  "Courier New",
  "Bookman Old Style",
  "Century Schoolbook",
];

// Single source of truth for the #FF4400-highlight color system and 6-color cycles (CC).
// Loaded from assets/color_system.json so Node and Python stay 100% synchronized.
const COLOR_SYSTEM = JSON.parse(
  fs.readFileSync(path.join(SKILL_ROOT, "assets", "color_system.json"), "utf8")
);
const DEFAULT_PALETTE = COLOR_SYSTEM.defaultPalette;
const PALETTES = COLOR_SYSTEM.palettes;
const DEFAULT_CC = PALETTES[DEFAULT_PALETTE].colorCycle;
const DEFAULT_FOCUS_CC = PALETTES[DEFAULT_PALETTE].focusCycle;

function hex(color) {
  const cleaned = String(color || "").replace(/^#/, "").trim();
  if (!/^[0-9A-Fa-f]{6}$/.test(cleaned)) {
    throw new Error(`Expected 6-digit hex color (no alpha), got ${JSON.stringify(color)}`);
  }
  return cleaned.toUpperCase();
}

function escapeXmlAttr(str) {
  return String(str || "").replace(/&/g, "&amp;");
}

function resolvePalette(baseOrName) {
  if (!baseOrName || baseOrName === "default") return PALETTES[DEFAULT_PALETTE];
  if (typeof baseOrName !== "string") return baseOrName;
  if (PALETTES[baseOrName]) return PALETTES[baseOrName];
  const low = baseOrName.toLowerCase().replace(/[^a-z0-9]/g, "");
  for (const [key, val] of Object.entries(PALETTES)) {
    const kLow = key.toLowerCase();
    const nLow = val.name.toLowerCase().replace(/[^a-z0-9]/g, "");
    if (kLow === low || nLow === low || kLow.startsWith(low)) {
      return val;
    }
  }
  throw new Error(
    `Unknown palette ${JSON.stringify(baseOrName)}. Available: ${Object.keys(PALETTES).join(", ")}`
  );
}

function buildTheme(baseOrName = DEFAULT_PALETTE, overrides = {}) {
  const base = resolvePalette(baseOrName);
  const mergedColors = { ...base.colors, ...(overrides.colors || {}) };
  for (const [k, v] of Object.entries(mergedColors)) {
    mergedColors[k] = hex(v);
  }
  const hasAccentOverride = Boolean(
    overrides.colors &&
      ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"].some(
        (k) => overrides.colors[k] !== undefined
      )
  );
  const rawCycle = overrides.colorCycle
    ? overrides.colorCycle
    : hasAccentOverride || !Array.isArray(base.colorCycle)
      ? [
          mergedColors.accent1,
          mergedColors.accent2,
          mergedColors.accent3,
          mergedColors.accent4,
          mergedColors.accent5,
          mergedColors.accent6,
        ]
      : base.colorCycle;
  const rawFocus = overrides.focusCycle
    ? overrides.focusCycle
    : hasAccentOverride || !Array.isArray(base.focusCycle)
      ? [
          mergedColors.accent2,
          mergedColors.accent6,
          mergedColors.accent3,
          mergedColors.accent5,
          mergedColors.accent4,
        ]
      : base.focusCycle;

  return {
    name: overrides.name || base.name,
    headFontFace: overrides.headFontFace || base.headFontFace || "Arial",
    bodyFontFace: overrides.bodyFontFace || base.bodyFontFace || "Arial",
    border: hex(overrides.border || base.border || PALETTES[DEFAULT_PALETTE].border),
    amber: hex(overrides.amber || base.amber || PALETTES[DEFAULT_PALETTE].amber),
    colors: mergedColors,
    colorCycle: rawCycle.map(hex),
    focusCycle: rawFocus.map(hex),
  };
}

// Always returns a fresh shadow object because pptxgenjs mutates options in place.
function makeShadow(opts = {}) {
  const offset = opts.offset !== undefined ? opts.offset : 1.5;
  if (offset < 0) {
    throw new Error(`Shadow offset must be >= 0 (got ${offset}); use angle: 270 to cast upward.`);
  }
  return {
    type: "outer",
    color: hex(opts.color || PALETTES[DEFAULT_PALETTE].colors.dk1),
    blur: opts.blur !== undefined ? opts.blur : 5,
    offset,
    angle: opts.angle !== undefined ? opts.angle : 45,
    opacity: opts.opacity !== undefined ? opts.opacity : 0.06,
  };
}

const _iconCache = new Map();

async function renderIcon(IconComponent, hexColor = "FFFFFF", size = 256) {
  const color = hex(hexColor);
  const key = `${IconComponent.name || "icon"}:${color}:${size}`;
  if (_iconCache.has(key)) return _iconCache.get(key);
  const { React, ReactDOMServer, sharp } = loadIconDeps();
  const svgRaw = ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComponent, { color: `#${color}`, size })
  );
  const buf = await sharp(Buffer.from(svgRaw)).resize(size, size).png().toBuffer();
  const dataUri = "image/png;base64," + buf.toString("base64");
  _iconCache.set(key, dataUri);
  return dataUri;
}

async function renderIconByName(pack, iconName, hexColor = "FFFFFF", size = 256) {
  const mod = require(`react-icons/${pack}`);
  const IconComponent = mod[iconName];
  if (!IconComponent) {
    throw new Error(`Icon "${iconName}" not found in react-icons/${pack}`);
  }
  return renderIcon(IconComponent, hexColor, size);
}

// Resolve either a SchemeColor value (e.g. "accent1") or a hex string into a guaranteed 6-digit hex
// for pptxgenjs fields that silently corrupt files if passed a scheme slot (gridlines, shadows,
// single-series bar chartColors).
function resolveHexColor(colorOrSlot, theme) {
  const raw = String(colorOrSlot || "").trim();
  const map = {
    tx1: theme.colors.dk1,
    dk1: theme.colors.dk1,
    tx2: theme.colors.dk2,
    dk2: theme.colors.dk2,
    bg1: theme.colors.lt1,
    lt1: theme.colors.lt1,
    bg2: theme.colors.lt2,
    lt2: theme.colors.lt2,
    accent1: theme.colors.accent1,
    accent2: theme.colors.accent2,
    accent3: theme.colors.accent3,
    accent4: theme.colors.accent4,
    accent5: theme.colors.accent5,
    accent6: theme.colors.accent6,
    hlink: theme.colors.hlink,
    folHlink: theme.colors.folHlink,
  };
  if (map[raw]) return map[raw];
  return hex(raw);
}

function loadTemplateProfile(profileOrPath) {
  if (!profileOrPath) return null;
  if (typeof profileOrPath === "object" && !Array.isArray(profileOrPath)) {
    return profileOrPath;
  }
  const target =
    profileOrPath === true || profileOrPath === "default"
      ? path.join(SKILL_ROOT, "template_profile.json")
      : path.resolve(String(profileOrPath));
  if (!fs.existsSync(target)) {
    throw new Error(
      `Template profile not found at ${target}. Run: python3 scripts/pptx_tool.py template-adapt`
    );
  }
  return JSON.parse(fs.readFileSync(target, "utf8"));
}

function createDeck(options = {}) {
  const tplProfile = options.templateProfile ? loadTemplateProfile(options.templateProfile) : null;

  const pres = new pptxgen();
  let W;
  let H;
  if (options.layout) {
    pres.layout = options.layout;
    W = options.layout === "LAYOUT_16x9" ? 10.0 : 13.333;
    H = options.layout === "LAYOUT_16x9" ? 5.625 : 7.5;
  } else if (tplProfile && tplProfile.canvas) {
    const dkLayout = tplProfile.canvas.deck_kit_layout;
    if (dkLayout === "LAYOUT_16x9" || dkLayout === "LAYOUT_WIDE") {
      pres.layout = dkLayout;
      W = dkLayout === "LAYOUT_16x9" ? 10.0 : 13.333;
      H = dkLayout === "LAYOUT_16x9" ? 5.625 : 7.5;
    } else if (tplProfile.canvas.width_in && tplProfile.canvas.height_in) {
      W = Number(tplProfile.canvas.width_in);
      H = Number(tplProfile.canvas.height_in);
      pres.defineLayout({ name: "OFFICIAL_CUSTOM", width: W, height: H });
      pres.layout = "OFFICIAL_CUSTOM";
    } else {
      pres.layout = "LAYOUT_WIDE";
      W = 13.333;
      H = 7.5;
    }
  } else {
    pres.layout = "LAYOUT_WIDE";
    W = 13.333;
    H = 7.5;
  }
  const scale = W / 13.333;

  const profileFontOverrides = {};
  if (tplProfile && tplProfile.theme) {
    if (tplProfile.theme.headFontFace) profileFontOverrides.headFontFace = tplProfile.theme.headFontFace;
    if (tplProfile.theme.bodyFontFace) profileFontOverrides.bodyFontFace = tplProfile.theme.bodyFontFace;
  }
  const mergedOverrides = { ...profileFontOverrides, ...(options.themeOverrides || {}) };
  const paletteChoice =
    options.theme ||
    options.palette ||
    (tplProfile && tplProfile.palette_key) ||
    DEFAULT_PALETTE;
  const theme = buildTheme(paletteChoice, mergedOverrides);
  pres.theme = {
    headFontFace: theme.headFontFace,
    bodyFontFace: theme.bodyFontFace,
  };
  if (options.title) pres.title = options.title;
  if (options.subject) pres.subject = options.subject;
  if (options.author) pres.author = options.author;
  if (options.company) pres.company = escapeXmlAttr(options.company);

  const C = pres.SchemeColor;
  const profileFooter =
    (tplProfile && tplProfile.approved_footers && tplProfile.approved_footers.primary_footer) || "";
  const footerText = options.footer || options.footerLeft || profileFooter || options.title || "";
  const hasComplianceFooter = Boolean(
    tplProfile &&
      tplProfile.approved_footers &&
      Array.isArray(tplProfile.approved_footers.all_detected) &&
      tplProfile.approved_footers.all_detected.some((f) => f.is_compliance)
  );
  const safeBox = (tplProfile && tplProfile.safe_content_box) || null;
  const marginX = +(
    safeBox && safeBox.margin_x ? Math.min(Math.max(safeBox.margin_x, 0.45 * scale), 0.9 * scale) : 0.55 * scale
  ).toFixed(3);
  const contentW = +(W - marginX * 2).toFixed(3);
  const headerBottomY = +(
    safeBox && safeBox.header_bottom_y
      ? Math.min(Math.max(safeBox.header_bottom_y, 1.15 * scale), 1.85 * scale)
      : 1.42 * scale
  ).toFixed(3);
  const footerY = +(
    safeBox && safeBox.footer_y
      ? Math.min(Math.max(safeBox.footer_y, H - 0.55 * scale), H - 0.30 * scale)
      : H - 0.42 * scale
  ).toFixed(3);

  function buildLogoObject(logoPath, bbox) {
    if (!logoPath || !fs.existsSync(logoPath)) return null;
    const lw = bbox && bbox.w > 0 ? Math.min(bbox.w, 2.2 * scale) : +(1.35 * scale).toFixed(3);
    const lh = bbox && bbox.h > 0 ? Math.min(bbox.h, 0.65 * scale) : +(0.38 * scale).toFixed(3);
    const lx = bbox && bbox.x >= 0 ? Math.min(bbox.x, W - marginX - lw) : +(W - marginX - lw).toFixed(3);
    const ly = bbox && bbox.y >= 0 ? Math.min(bbox.y, H - lh - 0.08) : +(0.26 * scale).toFixed(3);
    return {
      image: {
        path: logoPath,
        x: +lx.toFixed(3),
        y: +ly.toFixed(3),
        w: +lw.toFixed(3),
        h: +lh.toFixed(3),
      },
    };
  }

  const primaryLogo =
    options.includeLogo !== false && tplProfile && tplProfile.primary_logo
      ? tplProfile.primary_logo
      : null;
  const lightLogoObj =
    primaryLogo && primaryLogo.exported_path
      ? buildLogoObject(primaryLogo.exported_path, primaryLogo.bbox)
      : null;
  const darkLogoObj =
    options.darkLogoPath
      ? buildLogoObject(options.darkLogoPath, primaryLogo && primaryLogo.bbox)
      : options.logoOnDark && lightLogoObj
        ? lightLogoObj
        : null;

  const coverObjects = [];
  if (darkLogoObj) coverObjects.push(darkLogoObj);
  if (footerText && (options.footerOnCover || (hasComplianceFooter && options.footerOnCover !== false))) {
    coverObjects.push({
      text: {
        text: footerText,
        options: {
          x: marginX,
          y: footerY,
          w: contentW,
          h: +(0.26 * scale).toFixed(3),
          fontSize: Math.round(8.5 * scale),
          color: C.background2,
          align: "left",
          valign: "middle",
          margin: 0,
        },
      },
    });
  }

  pres.defineSlideMaster({
    title: "COVER_DARK",
    background: { color: C.text1 },
    objects: coverObjects,
  });

  pres.defineSlideMaster({
    title: "SECTION_DARK",
    background: { color: C.text1 },
    objects: [
      {
        placeholder: {
          options: {
            name: "kicker",
            type: "body",
            x: marginX,
            y: +(2.1 * scale).toFixed(3),
            w: contentW,
            h: +(0.35 * scale).toFixed(3),
            fontSize: Math.round(12 * scale),
            bold: true,
            charSpacing: 1.5,
            color: C.accent1,
            align: "left",
            margin: 0,
          },
          text: "SECTION",
        },
      },
      {
        placeholder: {
          options: {
            name: "title",
            type: "title",
            x: marginX,
            y: +(2.55 * scale).toFixed(3),
            w: contentW,
            h: +(1.35 * scale).toFixed(3),
            fontSize: Math.round(34 * scale),
            bold: true,
            color: C.background1,
            align: "left",
            margin: 0,
          },
          text: "Section Title",
        },
      },
      {
        placeholder: {
          options: {
            name: "subtitle",
            type: "body",
            x: marginX,
            y: +(4.05 * scale).toFixed(3),
            w: +(contentW * 0.85).toFixed(3),
            h: +(1.0 * scale).toFixed(3),
            fontSize: Math.round(16 * scale),
            color: C.background2,
            align: "left",
            margin: 0,
          },
          text: "Chapter conclusion",
        },
      },
    ],
  });

  const lightObjects = [
    {
      placeholder: {
        options: {
          name: "kicker",
          type: "body",
          x: marginX,
          y: +(0.32 * scale).toFixed(3),
          w: +(contentW - 1.2 * scale).toFixed(3),
          h: +(0.24 * scale).toFixed(3),
          fontSize: Math.round(10 * scale),
          bold: true,
          charSpacing: 1.2,
          color: C.accent1,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "SECTION KICKER",
      },
    },
    {
      placeholder: {
        options: {
          name: "title",
          type: "title",
          x: marginX,
          y: +(0.58 * scale).toFixed(3),
          w: contentW,
          h: +(0.78 * scale).toFixed(3),
          fontSize: Math.round(22 * scale),
          bold: true,
          color: C.text1,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "Action Title Assertion",
      },
    },
    {
      line: {
        x: marginX,
        y: +(footerY - 0.1 * scale).toFixed(3),
        w: contentW,
        h: 0,
        line: { color: theme.border, width: 0.75 },
      },
    },
  ];
  if (lightLogoObj) {
    lightObjects.push(lightLogoObj);
  }
  if (footerText) {
    lightObjects.push({
      text: {
        text: footerText,
        options: {
          x: marginX,
          y: footerY,
          w: +(contentW - 1.2 * scale).toFixed(3),
          h: +(0.26 * scale).toFixed(3),
          fontSize: Math.round(9 * scale),
          color: C.text2,
          align: "left",
          valign: "middle",
          margin: 0,
        },
      },
    });
  }

  pres.defineSlideMaster({
    title: "CONTENT_LIGHT",
    background: { color: C.background1 },
    margin: [+(0.4 * scale).toFixed(3), marginX, +(0.55 * scale).toFixed(3), marginX],
    objects: lightObjects,
    slideNumber: {
      x: +(W - marginX - 0.8 * scale).toFixed(3),
      y: footerY,
      w: +(0.8 * scale).toFixed(3),
      h: +(0.26 * scale).toFixed(3),
      fontSize: Math.round(9 * scale),
      bold: true,
      color: C.text2,
      align: "right",
      valign: "middle",
    },
  });

  const darkObjects = [
    {
      placeholder: {
        options: {
          name: "kicker",
          type: "body",
          x: marginX,
          y: +(0.32 * scale).toFixed(3),
          w: +(contentW - 1.2 * scale).toFixed(3),
          h: +(0.24 * scale).toFixed(3),
          fontSize: Math.round(10 * scale),
          bold: true,
          charSpacing: 1.2,
          color: C.accent1,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "SECTION KICKER",
      },
    },
    {
      placeholder: {
        options: {
          name: "title",
          type: "title",
          x: marginX,
          y: +(0.58 * scale).toFixed(3),
          w: contentW,
          h: +(0.78 * scale).toFixed(3),
          fontSize: Math.round(22 * scale),
          bold: true,
          color: C.background1,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "Dark Slide Title",
      },
    },
  ];
  if (darkLogoObj) {
    darkObjects.push(darkLogoObj);
  }
  if (footerText && (options.footerOnDark || (tplProfile && options.footerOnDark !== false))) {
    darkObjects.push({
      text: {
        text: footerText,
        options: {
          x: marginX,
          y: footerY,
          w: +(contentW - 1.2 * scale).toFixed(3),
          h: +(0.26 * scale).toFixed(3),
          fontSize: Math.round(9 * scale),
          color: C.background2,
          align: "left",
          valign: "middle",
          margin: 0,
        },
      },
    });
  }

  pres.defineSlideMaster({
    title: "CONTENT_DARK",
    background: { color: C.text1 },
    margin: [+(0.4 * scale).toFixed(3), marginX, +(0.55 * scale).toFixed(3), marginX],
    objects: darkObjects,
    slideNumber: {
      x: +(W - marginX - 0.8 * scale).toFixed(3),
      y: footerY,
      w: +(0.8 * scale).toFixed(3),
      h: +(0.26 * scale).toFixed(3),
      fontSize: Math.round(9 * scale),
      bold: true,
      color: C.background2,
      align: "right",
      valign: "middle",
    },
  });

  const declaredSections = new Set();

  function ensureSection(sectionTitle) {
    if (!sectionTitle) return undefined;
    if (!declaredSections.has(sectionTitle)) {
      pres.addSection({ title: sectionTitle });
      declaredSections.add(sectionTitle);
    }
    return sectionTitle;
  }

  function addCoverSlide(opts = {}) {
    const sec = ensureSection(opts.section || "Cover");
    const slide = pres.addSlide({ masterName: "COVER_DARK", sectionTitle: sec });
    const leftW = opts.snapshotItems ? +(contentW * 0.58).toFixed(3) : +(contentW * 0.82).toFixed(3);

    if (opts.kicker) {
      slide.addText(opts.kicker.toUpperCase(), {
        x: marginX,
        y: +(1.1 * scale).toFixed(3),
        w: leftW,
        h: +(0.32 * scale).toFixed(3),
        fontSize: Math.round(11 * scale),
        bold: true,
        charSpacing: 1.8,
        color: C.accent1,
        align: "left",
        margin: 0,
        isTextBox: true,
        objectName: "CoverKicker",
      });
    }

    slide.addText(opts.title || "Presentation Title", {
      x: marginX,
      y: +(1.52 * scale).toFixed(3),
      w: leftW,
      h: +(2.1 * scale).toFixed(3),
      fontSize: Math.round(36 * scale),
      bold: true,
      color: C.background1,
      align: "left",
      valign: "top",
      margin: 0,
      isTextBox: true,
      objectName: "CoverTitle",
    });

    if (opts.subtitle) {
      slide.addText(opts.subtitle, {
        x: marginX,
        y: +(3.75 * scale).toFixed(3),
        w: leftW,
        h: +(1.15 * scale).toFixed(3),
        fontSize: Math.round(16 * scale),
        color: C.background2,
        align: "left",
        valign: "top",
        margin: 0,
        isTextBox: true,
        objectName: "CoverSubtitle",
      });
    }

    if (opts.metaPairs && opts.metaPairs.length) {
      const metaY = +(5.55 * scale).toFixed(3);
      addHairline(slide, marginX, metaY - 0.18 * scale, leftW, 0, {
        color: theme.colors.accent6,
        width: 0.75,
        name: "CoverMetaRule",
      });
      const cols = Math.min(2, opts.metaPairs.length);
      const colW = +(leftW / cols - 0.15).toFixed(3);
      opts.metaPairs.forEach((pair, idx) => {
        const col = idx % cols;
        const row = Math.floor(idx / cols);
        const mx = +(marginX + col * (colW + 0.25)).toFixed(3);
        const my = +(metaY + row * 0.62 * scale).toFixed(3);
        slide.addText(
          [
            { text: String(pair.label).toUpperCase() + "\n", options: { fontSize: Math.round(9 * scale), bold: true, color: C.accent6, charSpacing: 1 } },
            { text: String(pair.value), options: { fontSize: Math.round(12 * scale), bold: false, color: C.background1 } },
          ],
          {
            x: mx,
            y: my,
            w: colW,
            h: +(0.54 * scale).toFixed(3),
            align: "left",
            valign: "top",
            margin: 0,
            isTextBox: true,
            objectName: `CoverMeta_${idx}`,
          }
        );
      });
    } else if (opts.meta) {
      const metaY = +(5.85 * scale).toFixed(3);
      addHairline(slide, marginX, metaY - 0.18 * scale, leftW, 0, {
        color: theme.colors.accent6,
        width: 0.75,
        name: "CoverMetaRule",
      });
      slide.addText(String(opts.meta), {
        x: marginX,
        y: metaY,
        w: leftW,
        h: +(0.36 * scale).toFixed(3),
        fontSize: Math.round(11.5 * scale),
        color: C.background2,
        align: "left",
        valign: "top",
        margin: 0,
        isTextBox: true,
        objectName: "CoverMetaLine",
      });
    }

    if (opts.snapshotItems && opts.snapshotItems.length) {
      const cardX = +(marginX + leftW + 0.45 * scale).toFixed(3);
      const cardW = +(W - marginX - cardX).toFixed(3);
      const cardY = +(1.3 * scale).toFixed(3);
      const cardH = +(4.9 * scale).toFixed(3);

      // Subtle dark glass-like snapshot frame
      slide.addShape(pres.ShapeType.roundRect, {
        x: cardX,
        y: cardY,
        w: cardW,
        h: cardH,
        rectRadius: 0.06,
        fill: { color: theme.colors.accent2, transparency: 55 },
        line: { color: theme.colors.accent6, width: 0.75 },
        objectName: "CoverSnapshotFrame",
      });

      slide.addText((opts.snapshotTitle || "KEY SNAPSHOT").toUpperCase(), {
        x: +(cardX + 0.3 * scale).toFixed(3),
        y: +(cardY + 0.28 * scale).toFixed(3),
        w: +(cardW - 0.6 * scale).toFixed(3),
        h: +(0.3 * scale).toFixed(3),
        fontSize: Math.round(10 * scale),
        bold: true,
        charSpacing: 1.4,
        color: C.accent1,
        margin: 0,
        isTextBox: true,
        objectName: "CoverSnapshotTitle",
      });

      const slotH = +((cardH - 0.85 * scale) / opts.snapshotItems.length).toFixed(3);
      opts.snapshotItems.forEach((item, i) => {
        const iy = +(cardY + 0.72 * scale + i * slotH).toFixed(3);
        if (i > 0) {
          addHairline(slide, cardX + 0.3 * scale, iy - 0.1 * scale, cardW - 0.6 * scale, 0, {
            color: theme.colors.accent6,
            width: 0.5,
            name: `CoverSnapRule_${i}`,
          });
        }
        slide.addText(
          [
            { text: String(item.value) + "\n", options: { fontSize: Math.round(24 * scale), bold: true, color: C.background1 } },
            { text: String(item.label), options: { fontSize: Math.round(11 * scale), color: C.background2 } },
          ],
          {
            x: +(cardX + 0.3 * scale).toFixed(3),
            y: iy,
            w: +(cardW - 0.6 * scale).toFixed(3),
            h: +(slotH - 0.12 * scale).toFixed(3),
            align: "left",
            valign: "top",
            margin: 0,
            isTextBox: true,
            objectName: `CoverSnapItem_${i}`,
          }
        );
      });
    }

    if (opts.notes) slide.addNotes(opts.notes);
    return slide;
  }

  function addSectionSlide(opts = {}) {
    const sec = ensureSection(opts.section || opts.title || "Section");
    const slide = pres.addSlide({ masterName: "SECTION_DARK", sectionTitle: sec });
    slide.addText((opts.kicker || opts.number || "SECTION").toUpperCase(), {
      placeholder: "kicker",
      align: "left",
    });
    slide.addText(opts.title || "Section Title", {
      placeholder: "title",
      align: "left",
    });
    if (opts.conclusion || opts.subtitle) {
      slide.addText(opts.conclusion || opts.subtitle, {
        placeholder: "subtitle",
        align: "left",
      });
    }
    if (opts.notes) slide.addNotes(opts.notes);
    return slide;
  }

  function addContentSlide(opts = {}) {
    const sec = ensureSection(opts.section);
    const masterName = opts.dark ? "CONTENT_DARK" : "CONTENT_LIGHT";
    const slide = pres.addSlide({ masterName, sectionTitle: sec });
    if (opts.kicker) {
      slide.addText(opts.kicker.toUpperCase(), { placeholder: "kicker", align: "left" });
    }
    if (opts.title) {
      // Action titles should not end with a trailing period.
      const cleanTitle = String(opts.title).replace(/\.$/, "");
      slide.addText(cleanTitle, { placeholder: "title", align: "left" });
    }
    if (opts.notes) slide.addNotes(opts.notes);
    return slide;
  }

  function addHairline(slide, x, y, w, h = 0, opts = {}) {
    slide.addShape(pres.ShapeType.line, {
      x,
      y,
      w,
      h,
      line: {
        color: resolveHexColor(opts.color || theme.border, theme),
        width: opts.width !== undefined ? opts.width : 0.75,
        dashType: opts.dashType || "solid",
      },
      objectName: opts.name || "Hairline",
    });
  }

  function addCard(slide, opts) {
    slide.addShape(pres.ShapeType.roundRect, {
      x: opts.x,
      y: opts.y,
      w: opts.w,
      h: opts.h,
      rectRadius: opts.radius !== undefined ? opts.radius : 0.06,
      fill: { color: opts.fill || C.background2 },
      line: {
        color: resolveHexColor(opts.border || theme.border, theme),
        width: opts.borderWidth !== undefined ? opts.borderWidth : 0.75,
      },
      shadow: opts.shadow ? makeShadow(opts.shadow === true ? {} : opts.shadow) : undefined,
      objectName: opts.name || "Card",
    });
  }

  function addPill(slide, text, opts) {
    const fill = opts.fill || C.accent1;
    const textColor = opts.color || C.background1;
    slide.addShape(pres.ShapeType.roundRect, {
      x: opts.x,
      y: opts.y,
      w: opts.w,
      h: opts.h,
      rectRadius: 0.5,
      fill: { color: fill },
      line: { color: fill, width: 0 },
      objectName: opts.name || "PillShape",
    });
    slide.addText(String(text), {
      x: opts.x,
      y: opts.y,
      w: opts.w,
      h: opts.h,
      fontSize: opts.fontSize || 10,
      bold: opts.bold !== undefined ? opts.bold : true,
      color: textColor,
      align: "center",
      valign: "middle",
      margin: 0,
      isTextBox: true,
      objectName: (opts.name || "Pill") + "Text",
    });
  }

  function addIconBadge(slide, iconData, opts) {
    const size = opts.size || 0.44;
    const fill = opts.fill || C.accent1;
    slide.addShape(pres.ShapeType.ellipse, {
      x: opts.x,
      y: opts.y,
      w: size,
      h: size,
      fill: { color: fill },
      line: { color: fill, width: 0 },
      objectName: (opts.name || "IconBadge") + "Bg",
    });
    const pad = size * 0.22;
    slide.addImage({
      data: iconData,
      x: opts.x + pad,
      y: opts.y + pad,
      w: size - pad * 2,
      h: size - pad * 2,
      altText: opts.altText || "Icon",
      objectName: (opts.name || "IconBadge") + "Glyph",
    });
  }

  function addBulletList(slide, items, opts) {
    const runs = items.map((item, idx) => {
      const isObj = typeof item === "object" && item !== null;
      const rawText = String(isObj ? item.text : item).replace(/^[•\-*]\s+/, "");
      const lead = isObj && item.lead ? String(item.lead) : null;
      const baseOpts = {
        bullet: true,
        paraSpaceAfter: opts.paraSpaceAfter !== undefined ? opts.paraSpaceAfter : 6,
        fontSize: opts.fontSize || 13,
        color: (isObj && item.color) || opts.color || C.text1,
        breakLine: idx < items.length - 1,
      };
      if (lead) {
        return [
          { text: lead + " ", options: { ...baseOpts, bold: true, breakLine: false } },
          { text: rawText, options: { ...baseOpts, bullet: false, bold: false } },
        ];
      }
      return [{ text: rawText, options: { ...baseOpts, bold: Boolean(isObj && item.bold) } }];
    }).flat();

    slide.addText(runs, {
      x: opts.x,
      y: opts.y,
      w: opts.w,
      h: opts.h,
      align: opts.align || "left",
      valign: opts.valign || "top",
      margin: opts.margin !== undefined ? opts.margin : 0,
      isTextBox: true,
      objectName: opts.name || "BulletList",
    });
  }

  // Open white KPI strip separated by vertical hairlines (avoids heavy grey card clutter).
  function addKpiStrip(slide, items, frame = {}) {
    const x = frame.x !== undefined ? frame.x : marginX;
    const y = frame.y !== undefined ? frame.y : headerBottomY + 0.12;
    const w = frame.w !== undefined ? frame.w : contentW;
    const h = frame.h !== undefined ? frame.h : 1.45;
    const n = items.length;
    const colW = w / n;

    addHairline(slide, x, y, w, 0, { color: theme.border, width: 0.75, name: "KpiTopRule" });
    addHairline(slide, x, y + h, w, 0, { color: theme.border, width: 0.75, name: "KpiBottomRule" });

    const anyExplicitAccent = items.some((it) => it.accent === true);
    items.forEach((item, i) => {
      const cx = x + i * colW;
      if (i > 0) {
        addHairline(slide, cx, y + 0.16, 0, h - 0.32, {
          color: theme.border,
          width: 0.75,
          name: `KpiDivider_${i}`,
        });
      }
      const padX = i === 0 ? 0.04 : 0.22;
      const subText = item.sublabel !== undefined ? item.sublabel : item.sub;
      const isHighlight = item.accent === true || (!anyExplicitAccent && item.accent !== false && i === 0);
      const valColor = item.accentColor || (isHighlight ? C.accent1 : C.text1);
      const runs = [
        {
          text: String(item.value),
          options: {
            fontSize: frame.valueFontSize || 30,
            bold: true,
            color: valColor,
            breakLine: true,
            paraSpaceAfter: 2,
          },
        },
        {
          text: String(item.label),
          options: {
            fontSize: frame.labelFontSize || 12,
            bold: true,
            color: C.text1,
            breakLine: Boolean(subText),
            paraSpaceAfter: 2,
          },
        },
      ];
      if (subText) {
        runs.push({
          text: String(subText),
          options: {
            fontSize: frame.subFontSize || 11,
            color: C.text2,
          },
        });
      }
      slide.addText(runs, {
        x: cx + padX,
        y: y + 0.14,
        w: colW - padX - 0.16,
        h: h - 0.24,
        align: "left",
        valign: "top",
        margin: 0,
        isTextBox: true,
        objectName: `KpiItem_${i}`,
      });
    });
  }

  // Open 2x2 hairline crosshair matrix (crisp, executive, zero box fatigue).
  function addHairlineMatrix(slide, cells, frame = {}) {
    const x = frame.x !== undefined ? frame.x : marginX;
    const y = frame.y !== undefined ? frame.y : headerBottomY + 0.12;
    const w = frame.w !== undefined ? frame.w : contentW;
    const h = frame.h !== undefined ? frame.h : footerY - y - 0.35;
    const halfW = w / 2;
    const halfH = h / 2;

    addHairline(slide, x + halfW, y + 0.08, 0, h - 0.16, {
      color: theme.border,
      width: 0.75,
      name: "MatrixVertRule",
    });
    addHairline(slide, x + 0.04, y + halfH, w - 0.08, 0, {
      color: theme.border,
      width: 0.75,
      name: "MatrixHorizRule",
    });

    cells.slice(0, 4).forEach((cell, i) => {
      const col = i % 2;
      const row = Math.floor(i / 2);
      const padL = col === 0 ? 0.02 : 0.28;
      const padR = col === 0 ? 0.28 : 0.02;
      const padT = row === 0 ? 0.08 : 0.24;
      const cx = x + col * halfW + padL;
      const cy = y + row * halfH + padT;
      const cw = halfW - padL - padR;

      if (cell.tag) {
        slide.addText(String(cell.tag).toUpperCase(), {
          x: cx,
          y: cy,
          w: cw,
          h: 0.24,
          fontSize: 10,
          bold: true,
          charSpacing: 1.0,
          color: cell.accentColor || (cell.accent ? C.accent1 : C.accent2),
          margin: 0,
          isTextBox: true,
          objectName: `MatrixTag_${i}`,
        });
      }

      const titleY = cell.tag ? cy + 0.25 : cy;
      slide.addText(String(cell.title), {
        x: cx,
        y: titleY,
        w: cw,
        h: 0.36,
        fontSize: 16,
        bold: true,
        color: C.text1,
        margin: 0,
        isTextBox: true,
        objectName: `MatrixTitle_${i}`,
      });

      const bodyY = titleY + 0.42;
      const bodyH = halfH - (bodyY - (y + row * halfH)) - 0.16;
      if (Array.isArray(cell.bullets)) {
        addBulletList(slide, cell.bullets, {
          x: cx,
          y: bodyY,
          w: cw,
          h: bodyH,
          fontSize: frame.fontSize || 12.5,
          paraSpaceAfter: 5,
          name: `MatrixBullets_${i}`,
        });
      } else if (cell.body) {
        slide.addText(String(cell.body), {
          x: cx,
          y: bodyY,
          w: cw,
          h: bodyH,
          fontSize: frame.fontSize || 12.5,
          color: C.text2,
          align: "left",
          valign: "top",
          margin: 0,
          isTextBox: true,
          objectName: `MatrixBody_${i}`,
        });
      }
    });
  }

  // Open badge-led signal rows separated by horizontal hairlines.
  function addSignalRows(slide, rows, frame = {}) {
    const x = frame.x !== undefined ? frame.x : marginX;
    const y = frame.y !== undefined ? frame.y : headerBottomY + 0.12;
    const w = frame.w !== undefined ? frame.w : contentW;
    const rowH = frame.rowH !== undefined
      ? frame.rowH
      : (frame.h !== undefined ? frame.h : footerY - y - 0.35) / rows.length;
    const badgeW = frame.badgeW || 1.45;
    const gap = 0.2;

    rows.forEach((row, i) => {
      const ry = y + i * rowH;
      if (i > 0) {
        addHairline(slide, x, ry, w, 0, { color: theme.border, width: 0.75, name: `SignalRule_${i}` });
      }
      addPill(slide, row.badge || String(i + 1), {
        x,
        y: ry + 0.16,
        w: badgeW,
        h: 0.34,
        fill: row.badgeColor || (row.accent ? C.accent1 : C.accent2),
        color: C.background1,
        fontSize: 9.5,
        name: `SignalBadge_${i}`,
      });
      const headline = row.headline !== undefined ? row.headline : (row.title || "");
      const runs = [
        {
          text: String(headline) + (row.detail ? "  " : ""),
          options: { fontSize: frame.fontSize || 13, bold: true, color: C.text1 },
        },
      ];
      if (row.detail) {
        runs.push({
          text: String(row.detail),
          options: { fontSize: frame.fontSize || 12.5, bold: false, color: C.text2 },
        });
      }
      slide.addText(runs, {
        x: x + badgeW + gap,
        y: ry + 0.12,
        w: w - badgeW - gap,
        h: rowH - 0.2,
        align: "left",
        valign: "top",
        margin: 0,
        isTextBox: true,
        objectName: `SignalText_${i}`,
      });
    });
  }

  // Open hairline action rows with a dedicated right-hand timing pill column (zero overlap!).
  function addActionRows(slide, rows, frame = {}) {
    const x = frame.x !== undefined ? frame.x : marginX;
    const y = frame.y !== undefined ? frame.y : headerBottomY + 0.15;
    const w = frame.w !== undefined ? frame.w : contentW;
    const h = frame.h !== undefined ? frame.h : footerY - y - 0.32;
    const pillW = frame.pillW || 1.45;
    const numW = 0.45;
    const bodyW = w - numW - pillW - 0.45;
    const headerH = 0.28;
    const rowH = (h - headerH) / rows.length;

    slide.addText("PRIORITY ACTION", {
      x: x + numW + 0.15,
      y,
      w: bodyW,
      h: headerH,
      fontSize: 9.5,
      bold: true,
      charSpacing: 1.0,
      color: C.text2,
      margin: 0,
      isTextBox: true,
      objectName: "ActionColHeader",
    });
    slide.addText((frame.windowLabel || "TARGET WINDOW").toUpperCase(), {
      x: x + w - pillW,
      y,
      w: pillW,
      h: headerH,
      fontSize: 9.5,
      bold: true,
      charSpacing: 1.0,
      color: C.text2,
      align: "center",
      margin: 0,
      isTextBox: true,
      objectName: "ActionWindowHeader",
    });
    addHairline(slide, x, y + headerH, w, 0, { color: theme.colors.dk1, width: 1, name: "ActionHeaderRule" });

    rows.forEach((row, i) => {
      const ry = y + headerH + i * rowH;
      if (i > 0) {
        addHairline(slide, x, ry, w, 0, { color: theme.border, width: 0.75, name: `ActionRule_${i}` });
      }
      addPill(slide, row.index || String(i + 1), {
        x,
        y: ry + 0.14,
        w: numW,
        h: 0.34,
        fill: row.indexColor || C.accent2,
        color: C.background1,
        fontSize: 11,
        name: `ActionNum_${i}`,
      });
      const actionText = row.action !== undefined ? row.action : (row.headline || "");
      const runs = [
        {
          text: String(actionText) + (row.detail ? "\n" : ""),
          options: { fontSize: frame.titleFontSize || 13.5, bold: true, color: C.text1, paraSpaceAfter: 2 },
        },
      ];
      if (row.detail) {
        runs.push({
          text: String(row.detail),
          options: { fontSize: frame.detailFontSize || 11.5, color: C.text2 },
        });
      }
      slide.addText(runs, {
        x: x + numW + 0.15,
        y: ry + 0.1,
        w: bodyW,
        h: rowH - 0.16,
        align: "left",
        valign: "top",
        margin: 0,
        isTextBox: true,
        objectName: `ActionText_${i}`,
      });
      if (row.window) {
        addPill(slide, row.window, {
          x: x + w - pillW,
          y: ry + 0.16,
          w: pillW,
          h: 0.32,
          fill: row.windowColor || theme.amber,
          color: C.background1,
          fontSize: 9.5,
          name: `ActionWindow_${i}`,
        });
      }
    });
  }

  // Horizontal timeline with continuous connector track and optional spotlight phase.
  function addTimeline(slide, steps, frame = {}) {
    const x = frame.x !== undefined ? frame.x : marginX;
    const y = frame.y !== undefined ? frame.y : headerBottomY + 0.2;
    const w = frame.w !== undefined ? frame.w : contentW;
    const h = frame.h !== undefined ? frame.h : 2.9;
    const n = steps.length;
    const gap = 0.22;
    const cardW = (w - gap * (n - 1)) / n;
    const nodeY = y + 0.22;
    const nodeSize = 0.42;

    addHairline(slide, x + cardW / 2, nodeY + nodeSize / 2, w - cardW, 0, {
      color: theme.border,
      width: 2,
      name: "TimelineTrack",
    });

    steps.forEach((step, i) => {
      const sx = x + i * (cardW + gap);
      const isSpot = Boolean(step.spotlight || step.highlight);
      const nodeFill = isSpot ? C.accent1 : step.color || C.accent2;

      if (isSpot) {
        addCard(slide, {
          x: sx - 0.05,
          y: y - 0.08,
          w: cardW + 0.1,
          h: h + 0.14,
          fill: C.accent2,
          border: theme.colors.accent2,
          shadow: true,
          name: `TimelineSpotBg_${i}`,
        });
      }

      slide.addShape(pres.ShapeType.ellipse, {
        x: sx + cardW / 2 - nodeSize / 2,
        y: nodeY,
        w: nodeSize,
        h: nodeSize,
        fill: { color: nodeFill },
        line: { color: C.background1, width: 1.5 },
        objectName: `TimelineNode_${i}`,
      });
      slide.addText(String(i + 1), {
        x: sx + cardW / 2 - nodeSize / 2,
        y: nodeY,
        w: nodeSize,
        h: nodeSize,
        fontSize: 12,
        bold: true,
        color: C.background1,
        align: "center",
        valign: "middle",
        margin: 0,
        isTextBox: true,
        objectName: `TimelineNum_${i}`,
      });

      const dateColor = isSpot ? C.background1 : C.accent2;
      const titleColor = isSpot ? C.background1 : C.text1;
      const bodyColor = isSpot ? C.background2 : C.text2;
      const detailText = step.detail !== undefined ? step.detail : (step.body || "");

      slide.addText(
        [
          { text: String(step.date).toUpperCase() + "\n", options: { fontSize: 10, bold: true, color: dateColor, paraSpaceAfter: 3 } },
          { text: String(step.title) + "\n", options: { fontSize: 13.5, bold: true, color: titleColor, paraSpaceAfter: 4 } },
          { text: String(detailText), options: { fontSize: 11, color: bodyColor } },
        ],
        {
          x: sx + 0.06,
          y: nodeY + nodeSize + 0.18,
          w: cardW - 0.12,
          h: h - (nodeSize + 0.45),
          align: "left",
          valign: "top",
          margin: 0,
          isTextBox: true,
          objectName: `TimelineText_${i}`,
        }
      );
    });
  }

  function resolveSeriesColors(seriesCount, opts = {}) {
    if (Array.isArray(opts.chartColors) && opts.chartColors.length) {
      return opts.chartColors.map((c) => resolveHexColor(c, theme));
    }
    if (opts.focusSeries !== undefined && opts.focusSeries !== null && opts.focusSeries !== false) {
      let focusIdx;
      if (opts.focusSeries === "last") {
        focusIdx = Math.max(0, seriesCount - 1);
      } else if (opts.focusSeries === "first" || opts.focusSeries === true) {
        focusIdx = 0;
      } else {
        focusIdx = Number(opts.focusSeries);
      }
      const out = [];
      let baseCursor = 0;
      for (let i = 0; i < Math.max(1, seriesCount); i++) {
        if (i === focusIdx) {
          out.push(theme.colors.accent1);
        } else {
          out.push(theme.focusCycle[baseCursor % theme.focusCycle.length]);
          baseCursor += 1;
        }
      }
      return out;
    }
    return theme.colorCycle.map((c) => resolveHexColor(c, theme));
  }

  // Decluttered native PowerPoint chart with automatic hex-only guards and safe label defaults.
  function addCleanChart(slide, chartType, seriesData, opts = {}) {
    const isStacked =
      opts.barGrouping === "stacked" || opts.barGrouping === "percentStacked";
    let labelPos = opts.dataLabelPosition;
    if (isStacked && labelPos === "outEnd") {
      throw new Error('dataLabelPosition "outEnd" corrupts stacked bar/column charts; use "ctr", "inEnd", or "inBase".');
    }
    if (!labelPos) {
      labelPos = isStacked ? "ctr" : "outEnd";
    }

    const resolvedColors = resolveSeriesColors(seriesData.length, opts);

    const chartOpts = {
      x: opts.x !== undefined ? opts.x : marginX,
      y: opts.y !== undefined ? opts.y : headerBottomY + 0.15,
      w: opts.w !== undefined ? opts.w : contentW,
      h: opts.h !== undefined ? opts.h : 4.5,
      chartColors: resolvedColors,
      showTitle: Boolean(opts.title),
      title: opts.title || undefined,
      titleFontFace: "+mj-lt",
      titleFontSize: opts.titleFontSize || 13,
      titleColor: resolveHexColor(opts.titleColor || theme.colors.dk1, theme),
      showLegend: opts.showLegend !== undefined ? opts.showLegend : seriesData.length > 1,
      legendPos: opts.legendPos || "b",
      legendFontFace: "+mn-lt",
      legendFontSize: 10,
      legendColor: resolveHexColor(theme.colors.dk2, theme),
      showValue: opts.showValue !== undefined ? opts.showValue : true,
      dataLabelPosition: labelPos,
      dataLabelFontFace: "+mn-lt",
      dataLabelFontSize: opts.dataLabelFontSize || 11,
      dataLabelColor: resolveHexColor(opts.dataLabelColor || theme.colors.dk1, theme),
      dataLabelFormatCode: opts.dataLabelFormatCode || undefined,
      catAxisLabelFontFace: "+mn-lt",
      catAxisLabelFontSize: opts.catAxisLabelFontSize || 11,
      catAxisLabelColor: resolveHexColor(theme.colors.dk1, theme),
      catGridLine: { style: "none" },
      valAxisLabelFontFace: "+mn-lt",
      valAxisLabelFontSize: opts.valAxisLabelFontSize || 10,
      valAxisLabelColor: resolveHexColor(theme.colors.dk2, theme),
      valAxisHidden: opts.valAxisHidden !== undefined ? opts.valAxisHidden : Boolean(opts.showValue !== false),
      valGridLine: opts.showValGrid
        ? { color: theme.border, size: 0.75, style: "solid" }
        : { style: "none" },
      barDir: opts.barDir || "bar",
      barGrouping: opts.barGrouping || "clustered",
      barGapWidthPct: opts.barGapWidthPct !== undefined ? opts.barGapWidthPct : 65,
      valAxisMinVal: opts.valAxisMinVal,
      valAxisMaxVal: opts.valAxisMaxVal,
      catAxisLineShow: opts.catAxisLineShow !== undefined ? opts.catAxisLineShow : false,
      valAxisLineShow: opts.valAxisLineShow !== undefined ? opts.valAxisLineShow : false,
    };

    // Strip undefined keys so pptxgenjs uses clean defaults.
    for (const k of Object.keys(chartOpts)) {
      if (chartOpts[k] === undefined) delete chartOpts[k];
    }

    const typeEnum =
      typeof chartType === "string" && pres.ChartType[chartType]
        ? pres.ChartType[chartType]
        : chartType;
    slide.addChart(typeEnum, seriesData, chartOpts);
  }

  // Executive styled table with header band, subtle alternating row tint, and alignment control.
  function addStyledTable(slide, headers, rows, opts = {}) {
    const x = opts.x !== undefined ? opts.x : marginX;
    const y = opts.y !== undefined ? opts.y : headerBottomY + 0.15;
    const w = opts.w !== undefined ? opts.w : contentW;
    const colAlign = opts.colAlign || opts.align || headers.map(() => "left");
    const fontSize = opts.fontSize || 11.5;
    const headerFill = resolveHexColor(opts.headerFill || theme.colors.dk1, theme);
    const altFill = resolveHexColor(opts.altFill || theme.colors.lt2, theme);
    const borderHex = theme.border;

    const borderStyle = { type: "solid", pt: 0.5, color: borderHex };
    const tableRows = [];

    tableRows.push(
      headers.map((hText, ci) => ({
        text: String(hText),
        options: {
          bold: true,
          fontSize: opts.headerFontSize || fontSize,
          color: theme.colors.lt1,
          fill: { color: headerFill },
          align: colAlign[ci] || "left",
          valign: "middle",
          border: [borderStyle, borderStyle, borderStyle, borderStyle],
          margin: [0.06, 0.08, 0.06, 0.08],
        },
      }))
    );

    rows.forEach((r, ri) => {
      const fillHex = ri % 2 === 1 ? altFill : theme.colors.lt1;
      tableRows.push(
        r.map((cell, ci) => {
          const isObj = typeof cell === "object" && cell !== null && !Array.isArray(cell);
          const cellText = isObj ? cell.text : cell;
          return {
            text: cellText,
            options: {
              fontSize,
              bold: isObj ? Boolean(cell.bold) : ci === 0 && opts.boldFirstCol,
              color: isObj && cell.color ? resolveHexColor(cell.color, theme) : theme.colors.dk1,
              fill: { color: isObj && cell.fill ? resolveHexColor(cell.fill, theme) : fillHex },
              align: (isObj && cell.align) || colAlign[ci] || "left",
              valign: "middle",
              border: [borderStyle, borderStyle, borderStyle, borderStyle],
              margin: [0.05, 0.08, 0.05, 0.08],
            },
          };
        })
      );
    });

    const tableOpts = {
      x,
      y,
      w,
      colW: opts.colW,
      rowH: opts.rowH,
      autoPage: Boolean(opts.autoPage),
      autoPageSlideStartY: opts.autoPage ? y : undefined,
      autoPageRepeatHeader: Boolean(opts.autoPage),
    };
    for (const k of Object.keys(tableOpts)) {
      if (tableOpts[k] === undefined) delete tableOpts[k];
    }
    slide.addTable(tableRows, tableOpts);
  }

  async function save(outPath) {
    await pres.writeFile({ fileName: outPath });
    await applyTheme(outPath, theme, outPath);
    return outPath;
  }

  return {
    pres,
    theme,
    templateProfile: tplProfile,
    safeBox,
    C,
    CC: theme.colorCycle,
    colorCycle: theme.colorCycle,
    focusCycle: theme.focusCycle,
    W,
    H,
    marginX,
    contentW,
    headerBottomY,
    footerY,
    NBH,
    ENDASH,
    addCoverSlide,
    addSectionSlide,
    addContentSlide,
    addHairline,
    addCard,
    addPill,
    addIconBadge,
    addBulletList,
    addKpiStrip,
    addHairlineMatrix,
    addSignalRows,
    addActionRows,
    addTimeline,
    addCleanChart,
    addStyledTable,
    renderIcon,
    renderIconByName,
    makeShadow,
    resolveHexColor: (c) => resolveHexColor(c, theme),
    resolveSeriesColors,
    save,
  };
}

module.exports = {
  createDeck,
  loadTemplateProfile,
  buildTheme,
  COLOR_SYSTEM,
  DEFAULT_PALETTE,
  PALETTES,
  DEFAULT_CC,
  DEFAULT_FOCUS_CC,
  SAFE_FONTS,
  NBH,
  ENDASH,
  hex,
  makeShadow,
  renderIcon,
  renderIconByName,
  applyTheme,
};
