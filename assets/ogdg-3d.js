/* OGDG visual layer: 3D isometric theme icons, robot hero, easier navigation.
   Loaded after the main inline script of index.html. It only re-defines the render functions
   and adds behaviour; the data and the original logic stay untouched. If index.html is
   regenerated from the workbook, re-add the three include lines (see README.md). */
(function () {
'use strict';
const A = 'assets/';

/* ---------- extra interface text ---------- */
Object.assign(UI.en, {
  home: 'Home', bubble: 'Hi! Let’s explore Africa’s open geodata.',
  p1t: 'Find a dataset', p1d: (n, t) => `${n} open datasets across ${t} themes, each with access links.`,
  p2t: 'See it applied', p2d: (n, s) => `${n} documented use cases in ${s} sectors.`,
  p3t: 'Start with the essentials', p3d: () => 'The team’s top-priority datasets to explore first.',
  filters: 'Filters', top: 'Back to top', prev: 'Previous', next: 'Next', seeAll: 'See all results',
  emptyHint: 'Try fewer words, or clear the filters.', themeWord: 'Theme', sectorWord: 'Sector',
  heroAlt: 'A robot guide pointing at a 3D map of Africa made of data'
});
Object.assign(UI.fr, {
  home: 'Accueil', bubble: 'Bonjour ! Explorons les géodonnées ouvertes de l’Afrique.',
  p1t: 'Trouver un jeu de données', p1d: (n, t) => `${n} jeux de données ouverts répartis en ${t} thèmes, avec leurs liens d’accès.`,
  p2t: 'Voir des applications concrètes', p2d: (n, s) => `${n} cas d’usage documentés dans ${s} secteurs.`,
  p3t: 'Commencer par l’essentiel', p3d: () => 'Les jeux de données prioritaires à explorer en premier.',
  filters: 'Filtres', top: 'Haut de page', prev: 'Précédent', next: 'Suivant', seeAll: 'Voir tous les résultats',
  emptyHint: 'Essayez moins de mots, ou effacez les filtres.', themeWord: 'Thème', sectorWord: 'Secteur',
  heroAlt: 'Un robot guide désignant une carte 3D de l’Afrique faite de données'
});

/* ---------- isometric drawing kit ---------- */
const s = 5, cx = 60, cy = 48, Z = 1.2;
const P = (x, y, z = 0) => [+(cx + (x - y) * 0.866 * s).toFixed(1), +(cy + (x + y) * 0.5 * s - z * s).toFixed(1)];
const pts = a => a.map(p => P(p[0], p[1], p[2] || 0).join(',')).join(' ');
const shade = (hex, f) => { const n = parseInt(hex.slice(1), 16);
  return '#' + [n >> 16, n >> 8 & 255, n & 255].map(v => Math.max(0, Math.min(255, Math.round(v * f))).toString(16).padStart(2, '0')).join(''); };
const poly = (a, fill, x = '') => `<polygon points="${pts(a)}" fill="${fill}" ${x}/>`;
const box = (x, y, z, w, d, h, c) =>
  poly([[x, y + d, z + h], [x + w, y + d, z + h], [x + w, y + d, z], [x, y + d, z]], shade(c, 0.74)) +
  poly([[x + w, y, z + h], [x + w, y + d, z + h], [x + w, y + d, z], [x + w, y, z]], shade(c, 0.56)) +
  poly([[x, y, z + h], [x + w, y, z + h], [x + w, y + d, z + h], [x, y + d, z + h]], c);
const flat = (a, fill, z = Z, x = '') => poly(a.map(p => [p[0], p[1], z]), fill, x);
const rect = (x, y, w, d, fill, z = Z, ex = '') => flat([[x, y], [x + w, y], [x + w, y + d], [x, y + d]], fill, z, ex);
const circ = (x, y, z, r, fill, ex = '') => { const p = P(x, y, z); return `<circle cx="${p[0]}" cy="${p[1]}" r="${r}" fill="${fill}" ${ex}/>`; };
const ell = (x, y, z, rx, ry, fill, ex = '') => { const p = P(x, y, z); return `<ellipse cx="${p[0]}" cy="${p[1]}" rx="${rx}" ry="${ry}" fill="${fill}" ${ex}/>`; };
const line = (a, b, st, w = 1.4, ex = '') => { const p = P(...a), q = P(...b);
  return `<line x1="${p[0]}" y1="${p[1]}" x2="${q[0]}" y2="${q[1]}" stroke="${st}" stroke-width="${w}" stroke-linecap="round" ${ex}/>`; };
const at = (x, y, z, inner) => { const p = P(x, y, z); return `<g transform="translate(${p[0]} ${p[1]})">${inner}</g>`; };
const base = c => box(0, 0, 0, 10, 10, Z, c);
const tree = (x, y, h, c, z = Z) => line([x, y, z], [x, y, z + h * 0.5], '#6b4a2f', 1.6) + circ(x, y, z + h * 0.85, h * 2.1, c) +
  circ(x - 0.3, y - 0.3, z + h * 1.0, h * 1.05, shade(c, 1.28), 'opacity=".55"');
const MINT = '#5fe3c8';

const ICONS = {
  ELE: () => base('#6f9a6a') + box(1.2, 1.2, Z, 7.6, 7.6, 0.9, '#86b074') + box(2.3, 2.3, Z + 0.9, 5.4, 5.4, 0.9, '#a9c383') +
    box(3.3, 3.3, Z + 1.8, 3.4, 3.4, 0.9, '#d4c48c') + box(4.2, 4.2, Z + 2.7, 1.6, 1.6, 1, '#f7f3ea'),
  SAT: () => base('#234a5e') + rect(0.8, 0.8, 3.8, 3.8, '#3f8f6a') + rect(5.3, 0.8, 3.9, 3.8, '#c9b46a') + rect(0.8, 5.3, 3.8, 3.9, '#4c86b8') +
    rect(5.3, 5.3, 3.9, 3.9, '#7fae5c') + poly([[5, 5, 6.6], [2.2, 7.8, Z], [7.8, 7.8, Z], [7.8, 2.2, Z]], MINT, 'opacity=".3"') +
    box(1.2, 4.6, 7.1, 2.8, 0.9, 0.15, '#3b82c4') + box(4.2, 4.2, 6.6, 1.6, 1.6, 1.3, '#e3e7ea') + box(6, 4.6, 7.1, 2.8, 0.9, 0.15, '#3b82c4'),
  LAN: () => base('#7d6547') + box(0.5, 0.5, Z, 4.3, 4.3, 0.6, '#4f9a57') + tree(1.8, 1.8, 1.5, '#2f7d45', Z + 0.6) + tree(3.5, 3, 1.8, '#3a8f52', Z + 0.6) +
    box(5.2, 0.5, Z, 4.3, 4.3, 0.35, '#e2c35a') + [1.5, 2.6, 3.7].map(y => line([5.8, y, Z + 0.36], [9, y, Z + 0.36], '#b8962e', 1)).join('') +
    box(0.5, 5.2, Z, 4.3, 4.3, 0.2, '#5aa9d6') + line([1.3, 7, Z + 0.22], [4, 7, Z + 0.22], '#d9f0fb', 1) +
    box(5.2, 5.2, Z, 4.3, 4.3, 0.5, '#c98b6b') + box(5.9, 5.9, Z + 0.5, 1.3, 1.3, 2, '#efe6da') + box(7.7, 7.3, Z + 0.5, 1.2, 1.2, 1.2, '#efe6da'),
  CLI: () => base('#5f9fc4') + circ(7.8, 1.6, 7, 15, '#f6b93b', 'opacity=".25"') + circ(7.8, 1.6, 7, 9.5, '#f6b93b') +
    [[3, 6.6], [4.4, 5.6], [5.8, 4.6], [4.2, 7.4]].map(p => line([p[0], p[1], 4.3], [p[0], p[1], 2.3], '#e3f5ff', 1.7)).join('') +
    circ(3, 6.3, 5.6, 7.5, '#fff') + circ(4.6, 5.2, 6.4, 9.5, '#fff') + circ(6.1, 4.2, 5.7, 7, '#eef4f8'),
  POP: () => { const H = [[0.8, 1.6, 1], [1.8, 5, 2.6], [1, 2.8, 1.6]], cells = [];
    for (let i = 0; i < 3; i++) for (let j = 0; j < 3; j++) cells.push([i, j, H[i][j]]);
    cells.sort((a, b) => (a[0] + a[1]) - (b[0] + b[1]));
    return base('#c2a878') + cells.map(([i, j, h]) => box(1 + i * 2.9, 1 + j * 2.9, Z, 2.2, 2.2, h,
      h < 1.2 ? '#f3d27a' : h < 2 ? '#eeaa55' : h < 3 ? '#e07b3f' : '#c44e2f')).join(''); },
  HYD: () => base('#74a06a') + flat([[3, 0], [5, 0], [5.6, 3], [7.6, 5.2], [7.2, 10], [5, 10], [5.3, 6.2], [3.5, 3.8]], '#3f9bd8') +
    ell(2.3, 7.3, Z, 9, 5, '#5ab4ea') + line([4.2, 1, Z], [4.6, 3, Z], '#cfeafc', 1) + line([6.3, 6.5, Z], [6.2, 8.8, Z], '#cfeafc', 1) +
    tree(8.4, 1.8, 1.6, '#3a8f52') + at(7.9, 2.6, 6.2, '<path d="M0,-10C7,-1 8,4 0,7C-8,4 -7,-1 0,-10Z" fill="#5ab4ea"/><path d="M-3,1C-3,3 -1.5,4.5 0.5,4.6" fill="none" stroke="#fff" stroke-width="1.3" stroke-linecap="round"/>'),
  ADM: () => base('#d2c9b6') + box(0.4, 0.4, Z, 4.4, 5.4, 0.6, '#e0a467') + box(5.2, 0.4, Z, 4.4, 3.4, 1, '#6fae8a') +
    box(0.4, 6.2, Z, 4.4, 3.4, 1.2, '#c98bb0') + box(5.2, 4.2, Z, 4.4, 5.4, 0.5, '#7b9fc9') +
    line([7.4, 2.1, Z + 1], [7.4, 2.1, Z + 3.4], '#7a2b22', 1.6) + circ(7.4, 2.1, Z + 4.2, 5, '#c0392b') + circ(7.4, 2.1, Z + 4.2, 1.9, '#fff'),
  SOI: () => box(0, 0, 0, 10, 10, 1.3, '#5b4130') + box(0, 0, 1.3, 10, 10, 1.2, '#8a6240') + box(0, 0, 2.5, 10, 10, 1, '#b98d5b') +
    box(0, 0, 3.5, 10, 10, 0.5, '#86b86b') + [1.2, 3.4, 5.6, 7.8].map(y => rect(0.8, y, 8.4, 0.9, '#5f9a4a', 4.02) +
      [1.6, 3.6, 5.6, 7.6].map(x => circ(x + 0.4, y + 0.45, 4.5, 2.3, '#3f8f45')).join('')).join(''),
  INF: () => base('#aab3b9') + rect(0, 4.3, 10, 1.4, '#4b5560') + rect(4.3, 0, 1.4, 10, '#4b5560') +
    [0.6, 2.4, 6.4, 8.2].map(v => line([v, 5, Z], [v + 1, 5, Z], '#fff', 0.9) + line([5, v, Z], [5, v + 1, Z], '#fff', 0.9)).join('') +
    box(0.9, 0.9, Z, 2.6, 2.6, 5, '#dfe5ea') + box(6.5, 0.9, Z, 2.6, 2.6, 2.6, '#e0a467') + box(0.9, 6.5, Z, 2.6, 2.6, 3.2, '#8fb7d8') + box(6.5, 6.5, Z, 2.6, 2.6, 1.6, '#dfe5ea'),
  BIO: () => base('#6c9a5b') + ell(6.9, 7.2, Z, 9, 5, '#5ab4ea') + tree(2, 2, 2.4, '#2f7d45') + tree(5.6, 1.8, 1.8, '#4d9a4f') +
    tree(3.7, 4.6, 2.8, '#3a8f52') + tree(7.8, 3.9, 2, '#2f7d45') + tree(2, 7.5, 1.9, '#4d9a4f') +
    circ(4.6, 8.4, Z + 0.2, 1.7, '#f6b93b') + circ(8.6, 8.9, Z + 0.2, 1.7, '#e86a8a') + circ(5.6, 6.2, Z + 0.2, 1.5, '#fff'),
  FIR: () => base('#3b302b') + rect(0.8, 0.8, 3.2, 2.6, '#7a3b22') + rect(6, 6.2, 3.2, 2.8, '#8f4a25') + rect(6.6, 1.2, 2.2, 1.8, '#5a3324') +
    circ(5, 5, Z + 2.4, 24, '#ff8a2a', 'opacity=".22"') + at(5, 5, Z,
      '<path d="M0,0C-16,-6 -13,-22 -4,-38C-3,-28 3,-26 4,-32C15,-21 17,-5 0,0Z" fill="#f2622a"/>' +
      '<path transform="scale(.62)" d="M0,0C-16,-6 -13,-22 -4,-38C-3,-28 3,-26 4,-32C15,-21 17,-5 0,0Z" fill="#f79a2e"/>' +
      '<path transform="scale(.32)" d="M0,0C-16,-6 -13,-22 -4,-38C-3,-28 3,-26 4,-32C15,-21 17,-5 0,0Z" fill="#ffd866"/>'),
  ATM: () => base('#74a06a') + rect(0.6, 0.6, 8.8, 8.8, '#8fd0ee', Z + 1.8, 'opacity=".6" stroke="#fff" stroke-width=".6"') +
    circ(3, 3, Z + 2.8, 1.6, '#fff', 'opacity=".9"') + circ(6.5, 5.5, Z + 2.9, 1.3, '#fff', 'opacity=".9"') +
    rect(0.6, 0.6, 8.8, 8.8, '#6fa9e6', Z + 3.8, 'opacity=".55" stroke="#fff" stroke-width=".6"') +
    circ(5, 3.4, Z + 4.8, 1.5, '#fff', 'opacity=".9"') + circ(3.2, 6.8, Z + 4.7, 1.2, '#fff', 'opacity=".9"') +
    rect(0.6, 0.6, 8.8, 8.8, '#b9a7e6', Z + 5.8, 'opacity=".55" stroke="#fff" stroke-width=".6"'),
  NTL: () => base('#0f1c33') + circ(8.6, 0.8, 7.6, 5.5, '#e9eefc') + circ(8.1, 0.5, 7.9, 4.6, '#0f1c33', 'opacity=".0"') +
    [[2, 2, 5], [4.8, 3, 9], [7.5, 2.4, 4], [3, 5.6, 6], [6.4, 6, 11], [8.2, 8, 5], [2.2, 8.2, 4], [5, 8.4, 6]].map(([x, y, r]) =>
      circ(x, y, Z, r, '#ffd76a', 'opacity=".28"') + circ(x, y, Z, r * 0.36, '#fff3c4')).join('') +
    line([4.8, 3, Z], [4.8, 3, Z + 3.4], '#ffd76a', 2.2, 'opacity=".75"') + line([6.4, 6, Z], [6.4, 6, Z + 5], '#ffd76a', 2.6, 'opacity=".8"') +
    line([3, 5.6, Z], [3, 5.6, Z + 2.2], '#ffd76a', 1.8, 'opacity=".7"'),
  OCE: () => box(0, 0, 0, 10, 10, Z, '#2f7fb0') + box(0, 0, Z, 10, 3.6, 0.7, '#e3cf9a') + box(0, 0, Z + 0.7, 10, 1.8, 0.6, '#7fb069') +
    tree(2.6, 0.9, 1.9, '#3a8f52', Z + 1.3) + tree(7.2, 0.8, 1.5, '#4d9a4f', Z + 1.3) +
    line([0.8, 5, Z], [9.2, 5, Z], '#bfe6fa', 1.3, 'opacity=".85"') + line([1.6, 6.8, Z], [4.4, 6.8, Z], '#bfe6fa', 1.2, 'opacity=".7"') +
    line([2.4, 8.7, Z], [8.6, 8.7, Z], '#bfe6fa', 1.2, 'opacity=".7"') +
    box(5.6, 6.5, Z, 2.4, 1.1, 0.5, '#f4efe6') + poly([[6.7, 7.05, Z + 0.5], [6.7, 7.05, Z + 3.2], [8, 7.05, Z + 0.5]], '#fff'),
  ENE: () => base('#7fa86f') + line([1.4, 5.6, Z], [1.4, 5.6, Z + 2], '#59636b', 1.2) + line([4.6, 5.6, Z], [4.6, 5.6, Z + 2], '#59636b', 1.2) +
    poly([[0.9, 5.4, Z + 2.3], [5.1, 5.4, Z + 2.3], [5.1, 8.8, Z + 0.3], [0.9, 8.8, Z + 0.3]], '#2f6fb3', 'stroke="#cfe2f5" stroke-width=".7"') +
    line([3, 5.4, Z + 2.3], [3, 8.8, Z + 0.3], '#cfe2f5', 0.7) + line([0.9, 7.1, Z + 1.3], [5.1, 7.1, Z + 1.3], '#cfe2f5', 0.7) +
    [[7, 2.6, 7.2, 15], [8.6, 6.6, 4.6, 10]].map(([x, y, h, r]) => line([x, y, Z], [x, y, Z + h], '#f2f5f6', 2.2) + at(x, y, Z + h,
      `<g stroke="#fff" stroke-width="2.6" stroke-linecap="round"><line x2="0" y2="${-r}"/><line x2="${(r * 0.87).toFixed(1)}" y2="${(r * 0.5).toFixed(1)}"/><line x2="${(-r * 0.87).toFixed(1)}" y2="${(r * 0.5).toFixed(1)}"/></g><circle r="2.4" fill="#e0a467"/>`)).join(''),
  CON: () => base('#234a5e') + [[2, 2], [8, 2], [2, 8], [8, 8]].map(p => line([p[0], p[1], Z], [5, 5, Z], MINT, 1.2, 'opacity=".9"')).join('') +
    box(1.4, 1.4, Z, 1.2, 1.2, 0.8, '#e0a467') + box(7.4, 1.4, Z, 1.2, 1.2, 0.8, '#e0a467') + box(1.4, 7.4, Z, 1.2, 1.2, 0.8, '#e0a467') +
    box(4.5, 4.5, Z, 1, 1, 5.4, '#e3e7ea') + box(7.4, 7.4, Z, 1.2, 1.2, 0.8, '#e0a467') +
    at(5, 5, Z + 6.1, `<circle r="2.6" fill="${MINT}"/><g fill="none" stroke="${MINT}" stroke-width="2" stroke-linecap="round"><path d="M-8,-5A10,10 0 0 1 8,-5"/><path d="M-14,-10A18,18 0 0 1 14,-10" opacity=".7"/></g>`),
  /* entry-point illustrations */
  STACK: () => box(0, 0, 0, 10, 10, 0.5, '#2f7fb0') + line([1, 6, 0.5], [9, 4, 0.5], '#bfe6fa', 1.2) +
    box(0, 0, 2.4, 10, 10, 0.5, '#6fae8a') + circ(3, 3, 3, 3, '#3a8f52') + circ(6.4, 6, 3, 4, '#3a8f52') +
    box(0, 0, 4.8, 10, 10, 0.5, '#e0a467') + [[2, 2], [5, 4], [7.6, 2.6], [3, 7], [7, 7.4]].map(p => circ(p[0], p[1], 5.35, 1.9, '#fff')).join('') +
    line([2, 2, 5.35], [5, 4, 5.35], '#fff', 1) + line([5, 4, 5.35], [7.6, 2.6, 5.35], '#fff', 1) + line([5, 4, 5.35], [3, 7, 5.35], '#fff', 1) + line([5, 4, 5.35], [7, 7.4, 5.35], '#fff', 1),
  CASE: () => base('#d2c9b6') + rect(0.6, 0.6, 8.8, 8.8, '#8fbf8a') + flat([[0.6, 5], [3, 4.2], [6, 6], [9.4, 5.2], [9.4, 9.4], [0.6, 9.4]], '#6fae8a') +
    box(1.4, 6.6, Z, 1.2, 1.2, 1.4, '#e0a467') + box(3.3, 6.6, Z, 1.2, 1.2, 2.6, '#e0a467') + box(5.2, 6.6, Z, 1.2, 1.2, 3.8, '#e0a467') +
    line([6.6, 2.6, Z], [6.6, 2.6, Z + 3.2], '#7a2b22', 1.8) + circ(6.6, 2.6, Z + 4.2, 6, '#c0392b') + circ(6.6, 2.6, Z + 4.2, 2.3, '#fff'),
  STAR: () => base('#1b5e3a') + box(1, 3.5, Z, 2.6, 3, 1.6, '#cfd6dc') + box(3.7, 3.5, Z, 2.6, 3, 3, '#e0a467') + box(6.4, 3.5, Z, 2.6, 3, 1, '#c98b6b') +
    at(5, 5, Z + 5.6, '<path d="M0,-11L3.2,-3.6 11,-3.4 4.9,1.6 7,9 0,4.6 -7,9 -4.9,1.6 -11,-3.4 -3.2,-3.6Z" fill="#ffd76a" stroke="#fff" stroke-width="1"/>')
};
const iconCache = {};
function isoIcon(code) {
  if (!(code in iconCache)) iconCache[code] = (ICONS[code] || ICONS.STACK)();
  return `<svg class="iso" viewBox="0 0 120 106" aria-hidden="true"><ellipse cx="60" cy="90" rx="44" ry="12" fill="#0b2a1a" opacity=".14"/>${iconCache[code]}</svg>`;
}
const cube = c => `<svg class="cube" viewBox="0 0 40 40" aria-hidden="true"><polygon points="6,13 20,20 20,36 6,29" fill="${shade(c, 0.74)}"/><polygon points="34,13 20,20 20,36 34,29" fill="${shade(c, 0.56)}"/><polygon points="20,5 34,13 20,20 6,13" fill="${c}"/></svg>`;
const themeCode = Object.fromEntries(DATA.themes.map(t => [t.name, t.code]));

/* ---------- home ---------- */
renderHome = function () {
  const top = DATA.datasets.filter(d => d.stars === 5)
    .sort((a, b) => (b.score || 0) - (a.score || 0) || b.useCases.length - a.useCases.length || a.name.localeCompare(b.name));
  const hiRel = DATA.usecases.filter(u => u.relevanceTier === 'High' && u.replicabilityTier === 'High')
    .sort((a, b) => (DIFF_ORDER[a.difficultyTier] ?? 9) - (DIFF_ORDER[b.difficultyTier] ?? 9) || (b.year || '').localeCompare(a.year || '') || a.id.localeCompare(b.id));
  const sectorCount = sc => DATA.usecases.filter(u => u.sectors.includes(sc)).length;
  const sectors = Object.keys(SECTOR_COLORS).filter(sc => sectorCount(sc));
  const nDs = DATA.datasets.length, nUc = DATA.usecases.length, nTh = DATA.themes.length;
  const maxT = Math.max(...DATA.themes.map(t => DATA.datasets.filter(d => d.theme === t.name).length));
  const heroM = T('heroB').match(/^(\S+)\s+([\s\S]+)$/), en = state.lang === 'en';
  const heroFirst = (heroM && en) ? heroM[1] : '', heroRest = (heroM && en) ? heroM[2] : T('heroB');
  const stat = (n, label, to) => `<div class="hstat" data-go="${to}" tabindex="0" role="link"><b>${n}</b><span>${label}</span></div>`;
  const path = (ico, t, d, attr) => `<div class="pcard" ${attr} tabindex="0" role="link"><div class="pico">${isoIcon(ico)}</div><div><div class="pt">${t}</div><div class="pd">${d}</div></div><span class="parrow">→</span></div>`;
  return `
  <section class="sheet hero3d">${TOPO}<div class="sheet-inner">
    <div class="herotext">
      <div class="kick">${T('kick')}</div>
      <h1>${T('heroA')}<span class="hm"> ${heroFirst}</span><br><span class="accent"><span class="hd">${heroFirst} </span>${heroRest}</span></h1>
      <p class="lede">${T('heroTag')}</p>
      <div class="herosearch">${SVG_SEARCH}<input id="homeq" placeholder="${T('searchAll')}" autocomplete="off"><kbd>/</kbd></div>
      <div class="hstats">${stat(nDs, T('nDatasets'), 'datasets')}${stat(nTh, T('nThemes'), 'datasets')}${stat(nUc, T('nUsecases'), 'usecases')}${stat(sectors.length, T('nSectors'), 'usecases')}</div>
      <div class="stamp">${T('upd')} · ${esc(DATA.meta.built)}</div>
    </div>
    <div class="herovis" id="herovis"><div class="stage">
      <div class="halo"></div>
      <picture><source media="(max-width:700px)" srcset="${A}hero-robot-africa-sm.webp">
        <img class="heroimg" src="${A}hero-robot-africa.webp" width="1480" height="1000" alt="${esc(T('heroAlt'))}"></picture>
      <div class="bubble">${T('bubble')}</div>
    </div></div>
  </div>
  <div class="paths">
    ${path('STACK', T('p1t'), T('p1d')(nDs, nTh), 'data-go="datasets"')}
    ${path('CASE', T('p2t'), T('p2d')(nUc, sectors.length), 'data-go="usecases"')}
    ${path('STAR', T('p3t'), T('p3d')(), 'data-scroll="prio"')}
  </div></section>
  <div class="homesection"><div class="sechead"><h2>${T('byTheme')}</h2><span class="seemore" onclick="go('datasets')">${T('seeDs')} →</span></div>
    <div class="tgrid">${DATA.themes.map(t => { const n = DATA.datasets.filter(d => d.theme === t.name).length;
      return `<div class="tcard" data-theme="${esc(t.name)}" tabindex="0" role="link"><div class="tico">${isoIcon(t.code)}</div>
        <div class="tbody"><div class="tn">${esc(L(t.name))}</div><div class="tk">${n} ${n === 1 ? T('dsOne') : T('nDatasets')}</div><div class="bar"><i style="width:${Math.round(n / maxT * 100)}%"></i></div></div></div>`; }).join('')}</div></div>
  <div class="homesection"><div class="sechead"><h2>${T('bySector')}</h2><span class="seemore" onclick="go('usecases')">${T('seeUc')} →</span></div>
    <div class="sectionsub secnote">${T('secNote')}</div>
    <div class="sgrid">${sectors.map(sc => `<div class="scard" data-sector="${esc(sc)}" tabindex="0" role="link">${cube(SECTOR_COLORS[sc] || '#888')}<span class="sn">${esc(L(sc))}</span><b>${sectorCount(sc)}</b></div>`).join('')}</div></div>
  <div class="homesection" id="prio"><h2>${T('highPrio')}<span class="infowrap"><button class="infobtn ${state.info ? 'on' : ''}" id="infobtn" title="${esc(T('prioTip'))}">i</button>${state.info ? `<div class="pop" id="pop">${T('prioInfo')}</div>` : ''}</span></h2>
    <div class="sectionsub">${T('highPrioSub')}</div>
    ${carousel('carDs', top.map(dsCard).join(''))}</div>
  <div class="homesection"><h2>${T('highRel')}</h2>
    <div class="sectionsub">${T('highRelSub')}</div>
    ${carousel('carUc', hiRel.map(ucCard).join(''))}</div>`;
};

/* ---------- cards ---------- */
dsCard = function (d) {
  return `<div class="card dcard" data-go="datasets/${d.id}" tabindex="0" role="link">
    <div class="chead"><span class="cico">${isoIcon(themeCode[d.theme])}</span><div class="ctitle"><div class="kicker"><span>${d.id}</span>${stars(d.stars)}</div><h3>${esc(d.name)}</h3></div></div>
    <p class="desc">${esc(cut(d.description, 150))}</p>
    <div class="badgerow cardbottom"><span class="badge b-theme">${esc(L(d.theme))}</span>${areaBadge(d.area)}<span class="badge b-lic">${esc(L(d.licence))}</span></div>
    <div class="cardfoot">${T('ucCount')}: ${d.useCases.length}</div>
  </div>`;
};
ucCard = function (u) {
  return `<div class="card ucard" style="--sc:${SECTOR_COLORS[primary(u)] || '#6b736d'}" data-go="usecases/${u.id}" tabindex="0" role="link">
    <div class="kicker"><span>${u.code} · ${u.year} · ${esc(typeLabel(u))}</span></div>
    <h3>${esc(u.title)}</h3>
    <p class="desc">${esc(cut(u.summary, 150))}</p>
    <div class="badgerow cardbottom">${u.sectors.map(sectorBadge).join('')}<span class="badge b-country" title="${esc(u.countries.join(', '))}">${esc(countryLabel(u))}</span></div>
  </div>`;
};

/* ---------- detail pages: breadcrumb, theme illustration, previous / next ---------- */
const crumbs = (parts, last) => `<nav class="crumbs" aria-label="Breadcrumb">${parts.map(p => p.attr
  ? `<span class="crumb" ${p.attr} tabindex="0" role="link">${esc(p.label)}</span>` : `<a class="crumb" href="${p.href}">${esc(p.label)}</a>`).join('<i>›</i>')}<i>›</i><b>${esc(last)}</b></nav>`;
const prevNext = (prev, next, sec, label) => (prev || next) ? `<div class="pn">
  ${prev ? `<div class="pnl" data-go="${sec}/${prev.id}" tabindex="0" role="link"><span>← ${T('prev')}</span><b>${esc(cut(label(prev), 70))}</b></div>` : '<span></span>'}
  ${next ? `<div class="pnl r" data-go="${sec}/${next.id}" tabindex="0" role="link"><span>${T('next')} →</span><b>${esc(cut(label(next), 70))}</b></div>` : '<span></span>'}</div>` : '';
const emptyBox = h => h.replace('<div class="emptystate">', `<div class="emptystate robot"><img src="${A}robot-head.webp" alt="" width="96" height="96">`);

const _renderDataset = renderDataset;
renderDataset = function (id) {
  const d = dmap[id]; let h = _renderDataset(id);
  if (!d) return emptyBox(h);
  h = h.replace(/<a href="#\/datasets" class="backlink">[^<]*<\/a>/, crumbs([{ label: T('home'), href: '#/' }, { label: T('datasets'), href: '#/datasets' },
    { label: L(d.theme), attr: `data-theme="${esc(d.theme)}"` }], d.name));
  h = h.replace('<div class="detailcard">', `<div class="detailcard"><div class="dico">${isoIcon(themeCode[d.theme])}</div>`);
  const sib = DATA.datasets.filter(x => x.theme === d.theme).sort((a, b) => a.name.localeCompare(b.name)), i = sib.indexOf(d);
  return h + prevNext(sib[i - 1], sib[i + 1], 'datasets', x => x.name);
};
const _renderUseCase = renderUseCase;
renderUseCase = function (id) {
  const u = umap[id]; let h = _renderUseCase(id);
  if (!u) return emptyBox(h);
  const sc = primary(u);
  h = h.replace(/<a href="#\/usecases" class="backlink">[^<]*<\/a>/, crumbs([{ label: T('home'), href: '#/' }, { label: T('usecases'), href: '#/usecases' }]
    .concat(sc ? [{ label: L(sc), attr: `data-sector="${esc(sc)}"` }] : []), u.code));
  h = h.replace('<div class="detailcard">', `<div class="detailcard ucdetail" style="--sc:${SECTOR_COLORS[sc] || '#6b736d'}">`);
  const sib = DATA.usecases.filter(x => primary(x) === sc).sort((a, b) => a.id.localeCompare(b.id)), i = sib.indexOf(u);
  return h + prevNext(sib[i - 1], sib[i + 1], 'usecases', x => x.title);
};

/* ---------- search suggestions ---------- */
function closeSugg() { document.querySelectorAll('.sugg').forEach(x => x.remove()); }
function suggest(inp) {
  const host = inp.parentElement, q = inp.value.trim().toLowerCase();
  let boxEl = host.querySelector('.sugg');
  if (q.length < 2) { if (boxEl) boxEl.remove(); return; }
  const words = q.split(/\s+/).filter(Boolean);
  // every typed word must start a word somewhere in the record ("rain" finds rainfall, not terrain)
  const res = words.map(w => new RegExp('(^|[^a-z0-9À-ÿ])' + reEsc(w), 'i'));
  const hit = text => res.every(r => r.test(text));
  const ds = DATA.datasets.filter(d => hit(d.id + ' ' + d.name + ' ' + d.provider + ' ' + d.theme + ' ' + L(d.theme) + ' ' + d.description))
    .sort((a, b) => dsRel(b, words) - dsRel(a, words) || b.stars - a.stars || b.useCases.length - a.useCases.length).slice(0, 5);
  const uc = DATA.usecases.filter(u => hit(u.id + ' ' + u.title + ' ' + u.countries.join(' ') + ' ' + u.sectors.join(' ') + ' ' + u.sectors.map(L).join(' ')))
    .sort((a, b) => ucRel(b, words) - ucRel(a, words) || (b.year || '').localeCompare(a.year || '')).slice(0, 4);
  const th = DATA.themes.filter(t => hit(t.name + ' ' + L(t.name))).slice(0, 2);
  if (!boxEl) { boxEl = document.createElement('div'); boxEl.className = 'sugg'; host.appendChild(boxEl); }
  boxEl.innerHTML =
    (th.length ? `<div class="sh">${T('themeWord')}</div>` + th.map(t => `<div class="si" data-sth="${esc(t.name)}"><span class="sico">${isoIcon(t.code)}</span><span class="st">${esc(L(t.name))}</span></div>`).join('') : '') +
    (ds.length ? `<div class="sh">${T('datasets')}</div>` + ds.map(d => `<div class="si" data-sgo="datasets/${d.id}"><span class="sico">${isoIcon(themeCode[d.theme])}</span><span class="st">${esc(d.name)}<small>${esc(d.provider)}</small></span></div>`).join('') : '') +
    (uc.length ? `<div class="sh">${T('usecases')}</div>` + uc.map(u => `<div class="si" data-sgo="usecases/${u.id}"><span class="sico">${cube(SECTOR_COLORS[primary(u)] || '#888')}</span><span class="st">${esc(cut(u.title, 80))}<small>${esc(u.code)} · ${esc(u.year)}</small></span></div>`).join('') : '') +
    `<div class="si all" data-sgo="search/${encodeURIComponent(inp.value.trim())}">${T('seeAll')} “${esc(inp.value.trim())}” <kbd>↵</kbd></div>`;
  boxEl.querySelectorAll('.si').forEach(el => { el.onmousedown = e => e.preventDefault();
    el.onclick = () => { const v = el.dataset; closeSugg(); inp.value = ''; inp.blur();
      if (v.sth) { resetList('ds'); state.ds.f = { theme: [v.sth] }; keepFilters = true; go('datasets'); } else go(v.sgo); }; });
}
function wireSuggest(inp) { if (!inp) return; inp.setAttribute('autocomplete', 'off'); inp.oninput = () => suggest(inp);
  inp.onfocus = () => suggest(inp); inp.addEventListener('keydown', e => { if (e.key === 'Escape' || e.key === 'Enter') closeSugg(); }); }

/* ---------- after every render ---------- */
let fopen = false, seen = null;
const FKEY_ORDER = { ds: ['theme', 'stars', 'area', 'format', 'licence', 'update'], uc: ['sector', 'cp', 'relevanceTier', 'replicabilityTier', 'difficultyTier', 'type', 'year', 'country'] };
function enhance() {
  const [sec, id] = location.hash.replace(/^#\/?/, '').split('/');
  const app = document.getElementById('app'), fresh = seen !== location.hash; seen = location.hash;
  closeSugg();
  // home tab
  document.getElementById('tabs').insertAdjacentHTML('afterbegin', `<button class="${sec === '' ? 'active' : ''}" onclick="go('')">${T('home')}</button>`);
  document.body.dataset.page = sec || 'home';
  // list pages: banner, active-filter chips, mobile filter drawer
  const s2 = sec === 'datasets' ? 'ds' : sec === 'usecases' ? 'uc' : null;
  if (s2 && !id) {
    const ph = app.querySelector('.pagehead'); if (ph) ph.classList.add('ph-' + s2);
    const f = state[s2].f, chips = [];
    FKEY_ORDER[s2].forEach(k => (f[k] || []).forEach(v => chips.push(`<button class="fchip" data-fk="${k}" data-fv="${esc(v)}">${k === 'stars' ? '★'.repeat(+v) : esc(L(v))}<span>×</span></button>`)));
    const tbs = app.querySelectorAll('.layout .toolbar');
    if (chips.length && tbs[1]) tbs[1].insertAdjacentHTML('afterend', `<div class="fchips">${chips.join('')}<button class="fclear" data-clear2="${s2}">${T('clear')}</button></div>`);
    app.querySelectorAll('.fchip').forEach(el => el.onclick = () => { toggle(s2, el.dataset.fk, el.dataset.fv); router(); });
    app.querySelectorAll('[data-clear2]').forEach(el => el.onclick = () => { state[s2].f = {}; router(); });
    const fp = app.querySelector('.filterpanel');
    if (fp) { if (fresh) fopen = false; fp.classList.toggle('open', fopen);
      fp.insertAdjacentHTML('beforebegin', `<button class="fbtn ${fopen ? 'on' : ''}">${T('filters')}${chips.length ? ` (${chips.length})` : ''} ${CHEV}</button>`);
      app.querySelector('.fbtn').onclick = e => { fopen = !fopen; fp.classList.toggle('open', fopen); e.currentTarget.classList.toggle('on', fopen); }; }
    const es = app.querySelector('.emptystate');
    if (es) { es.classList.add('robot'); es.insertAdjacentHTML('afterbegin', `<img src="${A}robot-head.webp" alt="" width="96" height="96">`); es.insertAdjacentHTML('beforeend', `<small>${T('emptyHint')}</small>`); }
  }
  // keyboard access for clickable tiles
  app.querySelectorAll('[role="link"]').forEach(el => el.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); el.click(); } });
  app.querySelectorAll('[data-scroll]').forEach(el => el.onclick = () => { const t = document.getElementById(el.dataset.scroll); if (t) t.scrollIntoView({ behavior: 'smooth', block: 'start' }); });
  wireSuggest(document.getElementById('homeq'));
  // hero: pointer parallax
  const hv = document.getElementById('herovis');
  if (hv && matchMedia('(hover:hover) and (prefers-reduced-motion:no-preference)').matches) {
    const st = hv.querySelector('.stage'), hero = hv.closest('.sheet');
    hero.onmousemove = e => { const r = hv.getBoundingClientRect();
      const x = Math.max(-1, Math.min(1, (e.clientX - r.left - r.width / 2) / r.width)), y = Math.max(-1, Math.min(1, (e.clientY - r.top - r.height / 2) / r.height));
      st.style.transform = `rotateY(${(x * 9).toFixed(2)}deg) rotateX(${(-y * 7).toFixed(2)}deg)`; };
    hero.onmouseleave = () => { st.style.transform = ''; };
  }
  // entrance animation only when the page actually changed
  // play the entrance animation only for a new page; for re-renders caused by typing or filtering, switch it off so the content does not flash
  if (fresh) { app.classList.remove('enter'); void app.offsetWidth; app.classList.add('enter'); }
  else { app.classList.remove('enter'); }
}
const _bind = bind;
bind = function () { _bind(); enhance(); };

/* ---------- once ---------- */
wireSuggest(document.getElementById('topq'));
document.addEventListener('click', e => { if (!e.target.closest('.sugg') && !e.target.closest('.herosearch') && !e.target.closest('.topsearch')) closeSugg(); });
document.addEventListener('keydown', e => {
  if (e.key !== '/' || e.ctrlKey || e.metaKey || e.altKey || /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement.tagName)) return;
  const el = ['homeq', 'q-ds', 'q-uc', 'srchq', 'topq'].map(i => document.getElementById(i)).find(x => x && x.offsetParent);
  if (el) { e.preventDefault(); el.focus(); }
});
const topBtn = document.createElement('button');
topBtn.className = 'totop'; topBtn.innerHTML = '↑'; topBtn.onclick = () => window.scrollTo({ top: 0, behavior: 'smooth' });
document.body.appendChild(topBtn);
const syncTop = () => { topBtn.classList.toggle('show', window.scrollY > 700); topBtn.title = T('top'); topBtn.setAttribute('aria-label', T('top')); };
window.addEventListener('scroll', syncTop, { passive: true });
document.querySelector('.brand').insertAdjacentHTML('afterbegin', `<img class="brandbot" src="${A}robot-head.webp" alt="" width="40" height="40">`);
document.documentElement.classList.add('ogdg3d');
router();
})();
