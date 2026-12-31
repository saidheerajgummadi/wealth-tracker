#!/usr/bin/env node
// Generates assets/css/dark.css — `.dark`-scoped overrides for every Tailwind
// color utility used in index.html and assets/js/*.js. Run via `npm run build:dark-css`.

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const OUT_FILE = path.join(ROOT, 'assets', 'css', 'dark.css');
const SCAN_FILES = [
  'index.html',
  'assets/js/app.js',
  'assets/js/utils.js',
  'assets/js/github.js',
  'assets/js/mutations.js',
  'assets/js/workbook.js',
  'assets/js/config.js',
  'assets/js/runtime-config.js'
];

// ---------- palette -----------------------------------------------------------

const SLATE = {
  50: '#f8fafc', 100: '#f1f5f9', 200: '#e2e8f0', 300: '#cbd5e1',
  400: '#94a3b8', 500: '#64748b', 600: '#475569', 700: '#334155',
  800: '#1e293b', 900: '#0f172a', 950: '#020617'
};

// Dark-mode targets for the neutral (slate) scale. Lightness is inverted:
// darker light-mode shades map to lighter dark-mode shades.
const SLATE_DARK = {
  bg:     { 50: SLATE[900], 100: SLATE[800], 200: SLATE[700], 600: SLATE[500], 800: SLATE[600], 900: SLATE[700] },
  text:   { 300: SLATE[500], 400: SLATE[500], 500: SLATE[400], 600: SLATE[300], 700: SLATE[200], 800: SLATE[100], 900: SLATE[50] },
  border: { 100: SLATE[800], 200: SLATE[700], 300: SLATE[600], 800: SLATE[800] },
  divide: { 50: SLATE[800], 100: SLATE[700] }
};


// Accent families: [50-tint base, 100-tint base, text-300, text-400, 500, 600, 700]
const FAMILIES = {
  indigo:  { t: '#6366f1', c300: '#a5b4fc', c400: '#818cf8', c500: '#6366f1', c600: '#4f46e5', c700: '#4338ca' },
  emerald: { t: '#10b981', c300: '#6ee7b7', c400: '#34d399', c500: '#10b981', c600: '#059669', c700: '#047857' },
  amber:   { t: '#f59e0b', c300: '#fcd34d', c400: '#fbbf24', c500: '#f59e0b', c600: '#d97706', c700: '#b45309' },
  rose:    { t: '#f43f5e', c300: '#fda4af', c400: '#fb7185', c500: '#f43f5e', c600: '#e11d48', c700: '#be123c' },
  sky:     { t: '#0ea5e9', c300: '#7dd3fc', c400: '#38bdf8', c500: '#0ea5e9', c600: '#0284c7', c700: '#0369a1' },
  teal:    { t: '#14b8a6', c300: '#5eead4', c400: '#2dd4bf', c500: '#14b8a6', c600: '#0d9488', c700: '#0f766e' },
  violet:  { t: '#8b5cf6', c300: '#c4b5fd', c400: '#a78bfa', c500: '#8b5cf6', c600: '#7c3aed', c700: '#6d28d9' },
  pink:    { t: '#ec4899', c300: '#f9a8d4', c400: '#f472b6', c500: '#ec4899', c600: '#db2777', c700: '#be185d' }
};

// Special cases that don't fit the generic rules.
const SPECIAL = {
  'bg-white':            '#0f172a',
  'bg-white/70':         'rgba(148, 163, 184, 0.14)',
  'bg-white/95':         'rgba(15, 23, 42, 0.95)',
  'bg-slate-900/50':     'rgba(2, 6, 23, 0.6)',
  'from-slate-50':       '#020617',
  'to-slate-100':        '#0f172a',
  'via-indigo-50/40':    'rgba(129, 140, 248, 0.15)'
};

// ---------- helpers -----------------------------------------------------------

function hexToRgb(hex) {
  const n = parseInt(hex.slice(1), 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
}

function rgba(hex, alpha) {
  const [r, g, b] = hexToRgb(hex);
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

const UTIL_RE = /^(bg|text|border|ring|from|via|to|divide)-(white|black|slate|[a-z]+)(?:-(\d{2,3}))?(?:\/(\d{1,3}))?$/;

function esc(cls) {
  return cls.replace(/[^a-zA-Z0-9_-]/g, c => `\\${c}`);
}

// Maps a bare utility (no variants) to a CSS declaration, or null to skip.
function darkDecl(util) {
  const m = UTIL_RE.exec(util);
  if (!m) return null;
  const [, kind, family, shadeStr, opStr] = m;
  const shade = shadeStr ? Number(shadeStr) : null;
  const op = opStr ? Number(opStr) / 100 : 1;

  if (SPECIAL[util]) {
    return specialDecl(kind, util, SPECIAL[util]);
  }

  if (family === 'white') {
    if (kind === 'bg') return `background-color: ${util.endsWith('/95') ? 'rgba(15, 23, 42, 0.95)' : 'rgba(15, 23, 42, 0.7)'};`;
    if (kind === 'text') return 'color: #f8fafc;';
    return null;
  }
  if (family === 'black') return null;

  if (family === 'slate') {
    const table = SLATE_DARK[kind === 'divide' ? 'divide' : kind];
    if (!table) return null;
    let hex = table[shade];
    if (hex === undefined) {
      // shades not explicitly mapped: keep mid-dark defaults
      if (kind === 'bg') hex = shade >= 700 ? SLATE[700] : SLATE[800];
      else if (kind === 'text') hex = shade <= 300 ? SLATE[500] : SLATE[300];
      else hex = SLATE[700];
    }
    if (kind === 'ring') return `--tw-ring-color: ${hex};`;
    const prop = kind === 'bg' ? 'background-color' : kind === 'text' ? 'color' : 'border-color';
    return `${prop}: ${op < 1 ? rgba(hex, op) : hex};`;
  }

  const fam = FAMILIES[family];
  if (!fam) return null;

  if (kind === 'bg') {
    if (shade === 50) return `background-color: ${rgba(fam.t, 0.15 * op)};`;
    if (shade === 100) return `background-color: ${rgba(fam.t, 0.22 * op)};`;
    // 500/600/700 accent fills stay as-is (readable on dark)
    const hex = shade === 600 ? fam.c600 : shade === 700 ? fam.c700 : fam.c500;
    return `background-color: ${op < 1 ? rgba(hex, op) : hex};`;
  }
  if (kind === 'text') {
    if (shade === null || shade >= 700) return `color: ${fam.c300};`;
    if (shade === 600) return `color: ${fam.c300};`;
    if (shade === 500) return `color: ${fam.c400};`;
    if (shade === 400) return `color: ${fam.c400};`;
    return `color: ${fam.c300};`;
  }
  if (kind === 'border') {
    if (shade === 100) return `border-color: ${rgba(fam.t, 0.3 * op)};`;
    if (shade === 200) return `border-color: ${rgba(fam.t, 0.4 * op)};`;
    if (shade === 700) return `border-color: ${fam.c600};`;
    if (shade === 600) return `border-color: ${fam.c500};`;
    return `border-color: ${fam.c500};`;
  }
  if (kind === 'ring') return `--tw-ring-color: ${fam.c500};`;
  if (kind === 'from' || kind === 'via' || kind === 'to') {
    return `--tw-gradient-${kind}: ${fam.c500};`;
  }
  return null;
}

function specialDecl(kind, util, value) {
  if (kind === 'from' || kind === 'via' || kind === 'to') return `--tw-gradient-${kind}: ${value};`;
  if (kind === 'ring') return `--tw-ring-color: ${value};`;
  if (kind === 'text') return `color: ${value};`;
  if (kind === 'border' || kind === 'divide') return `border-color: ${value};`;
  return `background-color: ${value};`;
}

const VARIANT_PSEUDO = {
  hover: ':hover',
  focus: ':focus',
  focusvisible: ':focus-visible',
  focuswithin: ':focus-within',
  active: ':active',
  disabled: ':disabled',
  visited: ':visited',
  checked: ':checked',
  selection: '::selection',
  placeholder: '::placeholder',
  first: ':first-child',
  last: ':last-child',
  odd: ':nth-child(odd)',
  even: ':nth-child(even)',
  groupHover: '.group:hover &'
};

// ---------- scan ----------------------------------------------------------------

const tokenRe = /(?<![\w\-:/.-])(?:[a-zA-Z0-9_\-[\]()%.]+:)*(?:bg|text|border|ring|from|via|to|divide)-(?:white|black|slate|[a-z]+)(?:-\d{2,3})?(?:\/\d{1,3})?(?![\w\-/.])/g;

const tokens = new Set();
for (const rel of SCAN_FILES) {
  const file = path.join(ROOT, rel);
  if (!fs.existsSync(file)) continue;
  const src = fs.readFileSync(file, 'utf8');
  let m;
  while ((m = tokenRe.exec(src))) tokens.add(m[0]);
}

const rules = new Map(); // selector-body -> decls
const skipped = [];

for (const token of tokens) {
  const parts = token.split(':');
  const util = parts.pop();
  const variants = parts;

  const decl = darkDecl(util);
  if (!decl) { skipped.push(token); continue; }

  // Rebuild pseudo-classes for known variants; bail on unknown ones.
  let pseudo = '';
  let bad = false;
  for (const v of variants) {
    const p = VARIANT_PSEUDO[v];
    if (p === undefined || p.includes('&')) { bad = true; break; }
    pseudo += p;
  }
  if (bad) { skipped.push(token); continue; }

  const isDivide = util.startsWith('divide-');
  const selector = `.dark .${esc(token)}${pseudo}`;
  const body = isDivide
    ? `${selector} > :not([hidden]) ~ :not([hidden]) { ${decl} }`
    : `${selector} { ${decl} }`;
  if (!rules.has(body)) rules.set(body, true);
}

// ---------- base dark styles -----------------------------------------------------

const base = `/* AUTO-GENERATED by scripts/build-dark-css.mjs — do not edit directly.
   Dark-theme overrides for the light-mode Tailwind utilities used across the app.
   Activated by adding .dark to <html> (see inline theme script in index.html). */

html.dark {
  color-scheme: dark;
}

html.dark body {
  background-color: #020617;
  color: #e2e8f0;
}

html.dark ::-webkit-scrollbar-track {
  background: #0f172a;
}
html.dark ::-webkit-scrollbar-thumb {
  background: #334155;
}
html.dark ::-webkit-scrollbar-thumb:hover {
  background: #475569;
}

`;

const css = base + [...rules.keys()].join('\n') + '\n';
fs.mkdirSync(path.dirname(OUT_FILE), { recursive: true });
fs.writeFileSync(OUT_FILE, css, 'utf8');

console.log(`Wrote ${path.relative(ROOT, OUT_FILE)} — ${rules.size} rules from ${tokens.size} tokens.`);
if (skipped.length) console.log(`Skipped ${skipped.length} tokens: ${[...new Set(skipped)].join(', ')}`);
