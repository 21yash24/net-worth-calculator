import fs from 'fs';
import path from 'path';
import { execFileSync } from 'child_process';

const DOMAIN = 'https://getnetworthcalculator.com';
const DIST_DIR = path.resolve('dist');

// On shallow CI clones (e.g. Cloudflare Workers Builds --depth=1), git log reports
// HEAD date for every file. Preserve committed public/sitemap.xml + public/_redirects.
function isShallowClone() {
  try {
    const shallow = execFileSync('git', ['rev-parse', '--is-shallow-repository'], {
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
    }).trim();
    if (shallow === 'true') return true;
    const count = parseInt(
      execFileSync('git', ['rev-list', '--count', 'HEAD'], {
        encoding: 'utf8',
        stdio: ['ignore', 'pipe', 'ignore'],
      }).trim(),
      10
    );
    return !Number.isFinite(count) || count <= 5;
  } catch {
    return true;
  }
}

function gitLastMod(relPath, fallback = '2026-10-29') {
  try {
    const out = execFileSync('git', ['log', '-1', '--format=%cs', '--', relPath], {
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
    }).trim();
    return /^\d{4}-\d{2}-\d{2}$/.test(out) ? out : fallback;
  } catch {
    return fallback;
  }
}

// Excluded from sitemap:
// - Paid download portals (/downloads/*)
// - Non-canonical duplicate pages canonicalized elsewhere (/net-worth-by-age-30/40/50 -> /net-worth-at-30/40/50)
// - Programmatic noindex doorway pages (/net-worth-at-<bracket>-in-<city|state>)
const NON_CANONICAL = new Set([
  '/net-worth-by-age-30',
  '/net-worth-by-age-40',
  '/net-worth-by-age-50',
]);

const DOORWAY_RE = /^\/net-worth-at-(?:under-35|35-to-44|45-to-54|55-to-64|65-to-74|75-plus)-in-/;

function shouldIndexInSitemap(route) {
  if (route.startsWith('/downloads/')) return false;
  if (NON_CANONICAL.has(route)) return false;
  if (DOORWAY_RE.test(route)) return false;
  return true;
}

function sourceFileForRoute(route) {
  if (route === '/') return 'src/pages/index.astro';
  if (route.startsWith('/state/')) return 'src/pages/state/[state].astro';
  if (route.startsWith('/career/')) return 'src/pages/career/[slug].astro';
  if (route.startsWith('/net-worth/')) return 'src/pages/net-worth/[milestone]-at-[age].astro';
  if (route.startsWith('/author/')) return `src/pages${route}.astro`;
  if (route.startsWith('/tools/')) return `src/pages${route}.astro`;
  const direct = `src/pages${route}.astro`;
  if (fs.existsSync(direct)) return direct;
  return 'src/pages/[lang]/index.astro';
}

function getAllHtmlRoutes(dir, fileList = []) {
  if (!fs.existsSync(dir)) return fileList;
  const files = fs.readdirSync(dir);
  for (const file of files) {
    const fullPath = path.join(dir, file);
    if (fs.statSync(fullPath).isDirectory()) {
      getAllHtmlRoutes(fullPath, fileList);
    } else if (file.endsWith('.html')) {
      if (file === '404.html') continue;
      const relPath = path.relative(DIST_DIR, fullPath).replace(/\\/g, '/');
      let route;
      if (relPath === 'index.html') route = '/';
      else if (relPath.endsWith('/index.html')) route = '/' + relPath.replace(/\/index\.html$/, '');
      else route = '/' + relPath.replace(/\.html$/, '');
      fileList.push(route);
    }
  }
  return fileList;
}

if (isShallowClone() && fs.existsSync('public/sitemap.xml')) {
  if (fs.existsSync('dist')) {
    fs.copyFileSync('public/sitemap.xml', path.join(DIST_DIR, 'sitemap.xml'));
    if (fs.existsSync('public/_redirects')) {
      fs.copyFileSync('public/_redirects', path.join(DIST_DIR, '_redirects'));
    }
  }
  console.log('Shallow clone detected — preserved committed public/sitemap.xml with real lastmod dates.');
  process.exit(0);
}

const allRoutes = Array.from(new Set(getAllHtmlRoutes(DIST_DIR))).sort((a, b) => {
  if (a === '/') return -1;
  if (b === '/') return 1;
  return a.localeCompare(b);
});

const sitemapRoutes = allRoutes.filter(shouldIndexInSitemap);

// Real per-route lastmod dates from git history
const modCache = new Map();
function getMod(route) {
  const src = sourceFileForRoute(route);
  if (!modCache.has(src)) modCache.set(src, gitLastMod(src));
  return modCache.get(src);
}

let sitemapXml = `<?xml version="1.0" encoding="UTF-8"?>\n`;
sitemapXml += `<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n`;

for (const r of sitemapRoutes) {
  const url = r === '/' ? `${DOMAIN}/` : `${DOMAIN}${r}`;
  const priority = r === '/' ? '1.0' : (r.split('/').length <= 2 ? '0.8' : '0.6');
  const changefreq = r === '/' ? 'weekly' : 'monthly';
  sitemapXml += `  <url>\n    <loc>${url}</loc>\n    <lastmod>${getMod(r)}</lastmod>\n    <changefreq>${changefreq}</changefreq>\n    <priority>${priority}</priority>\n  </url>\n`;
}
sitemapXml += `</urlset>\n`;

fs.writeFileSync(path.join(DIST_DIR, 'sitemap.xml'), sitemapXml, 'utf-8');
fs.writeFileSync(path.resolve('public/sitemap.xml'), sitemapXml, 'utf-8');

// Remove stale duplicate sitemap-index.xml if present
for (const stale of ['public/sitemap-index.xml', path.join(DIST_DIR, 'sitemap-index.xml')]) {
  if (fs.existsSync(stale)) fs.unlinkSync(stale);
}

// Clean canonical 301 rules (trailing-slash -> canonical slash-less, indexed pages only)
let redirectsTxt = `# Canonical 301 Redirects\n`;
redirectsTxt += `/sitemap.XML /sitemap.xml 301\n`;
redirectsTxt += `/sitemap-index.xml /sitemap.xml 301\n`;
redirectsTxt += `/sitemap_index.xml /sitemap.xml 301\n`;
redirectsTxt += `/net-worth-by-age-30 /net-worth-at-30 301\n`;
redirectsTxt += `/net-worth-by-age-40 /net-worth-at-40 301\n`;
redirectsTxt += `/net-worth-by-age-50 /net-worth-at-50 301\n\n`;

for (const r of sitemapRoutes) {
  if (r !== '/') {
    redirectsTxt += `${r}/ ${r} 301\n`;
  }
}

fs.writeFileSync(path.join(DIST_DIR, '_redirects'), redirectsTxt, 'utf-8');
fs.writeFileSync(path.resolve('public/_redirects'), redirectsTxt, 'utf-8');

console.log(`Generated sitemap.xml with ${sitemapRoutes.length} indexable URLs (excluded ${allRoutes.length - sitemapRoutes.length} doorway/non-canonical/download URLs).`);
console.log(`Generated _redirects with ${sitemapRoutes.length - 1 + 6} clean 301 rules.`);
