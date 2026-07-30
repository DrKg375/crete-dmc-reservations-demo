const fs = require('fs');
const path = require('path');
const { validateData } = require('./validation');

/* CLI:
     node build.js                          -> data.json      -> index.html
     node build.js --demo                   -> data.demo.json -> docs/index.html
     node build.js --data X.json --out Y    -> explicit paths

   The --demo target exists so a publishable build can be produced without
   ever compiling the real database into a shareable file. */
const argv = process.argv.slice(2);
const argOf = flag => {
  const i = argv.indexOf(flag);
  return i !== -1 && argv[i + 1] ? argv[i + 1] : null;
};
const isDemo = argv.includes('--demo');

const dataPath = path.resolve(__dirname, argOf('--data') || (isDemo ? 'data.demo.json' : 'data.json'));
const appPath = path.join(__dirname, 'app.html');
const validationPath = path.join(__dirname, 'validation.js');
const outputPath = path.resolve(__dirname, argOf('--out') || (isDemo ? 'docs/index.html' : 'index.html'));

console.log('--- Compilation Started ---');
console.log(`    data: ${path.relative(__dirname, dataPath)}  ->  out: ${path.relative(__dirname, outputPath)}`);

// A demo build must never be compiled from the real database
if (isDemo && /(^|[\\/])data\.json$/.test(dataPath)) {
  console.error('Refusing to build a demo from data.json — run make_demo_data.js first.');
  process.exit(1);
}

// 1. Load and validate data.json
if (!fs.existsSync(dataPath)) {
  console.error('Error: data.json not found!');
  process.exit(1);
}
const dataContent = fs.readFileSync(dataPath, 'utf8');
let data;
try {
  data = JSON.parse(dataContent);
} catch (e) {
  console.error('Error parsing data.json:', e.message);
  process.exit(1);
}

const validationResult = validateData(data);
if (!validationResult.valid) {
  console.error('Error: data.json is invalid! Compilation aborted.');
  console.error('Validation errors found:');
  validationResult.errors.forEach(err => console.error(`- ${err}`));
  process.exit(1);
}
console.log('✔ data.json validated successfully.');

// 2. Load app.html and validation.js
if (!fs.existsSync(appPath)) {
  console.error('Error: app.html not found! Please create it first.');
  process.exit(1);
}
let appHtml = fs.readFileSync(appPath, 'utf8');

if (!fs.existsSync(validationPath)) {
  console.error('Error: validation.js not found!');
  process.exit(1);
}
const validationJs = fs.readFileSync(validationPath, 'utf8');

// 3. Inject validation logic
if (appHtml.includes('/* VALIDATION_PLACEHOLDER */')) {
  appHtml = appHtml.replace('/* VALIDATION_PLACEHOLDER */', validationJs);
  console.log('✔ inlined validation.js.');
} else {
  console.warn('Warning: /* VALIDATION_PLACEHOLDER */ comment not found in app.html.');
}

// 3.2. Inject the XLSX import pipeline (the SheetJS parser itself stays a
// separate lazily-loaded file — see vendor/ — so index.html stays lean)
const importPath = path.join(__dirname, 'xlsx_import.js');
if (fs.existsSync(importPath)) {
  const importJs = fs.readFileSync(importPath, 'utf8');
  if (appHtml.includes('/* XLSX_IMPORT_PLACEHOLDER */')) {
    appHtml = appHtml.replace('/* XLSX_IMPORT_PLACEHOLDER */', importJs);
    console.log('✔ inlined xlsx_import.js.');
  } else {
    console.warn('Warning: /* XLSX_IMPORT_PLACEHOLDER */ not found in app.html.');
  }
} else {
  console.warn('Warning: xlsx_import.js not found, spreadsheet import will be unavailable.');
}

// 3.5. Inject Leaflet library (CSS and JS)
const leafletCssPath = path.join(__dirname, 'leaflet.css');
const leafletJsPath = path.join(__dirname, 'leaflet.js');

if (fs.existsSync(leafletCssPath)) {
  const leafletCss = fs.readFileSync(leafletCssPath, 'utf8');
  if (appHtml.includes('/* LEAFLET_CSS_PLACEHOLDER */')) {
    appHtml = appHtml.replace('/* LEAFLET_CSS_PLACEHOLDER */', leafletCss);
    console.log('✔ inlined leaflet.css.');
  } else {
    console.warn('Warning: /* LEAFLET_CSS_PLACEHOLDER */ not found in app.html.');
  }
} else {
  console.warn('Warning: leaflet.css not found, skipping inlining.');
}

if (fs.existsSync(leafletJsPath)) {
  const leafletJs = fs.readFileSync(leafletJsPath, 'utf8');
  if (appHtml.includes('<!-- LEAFLET_JS_PLACEHOLDER -->')) {
    appHtml = appHtml.replace('<!-- LEAFLET_JS_PLACEHOLDER -->', `<script>${leafletJs}</script>`);
    console.log('✔ inlined leaflet.js.');
  } else {
    console.warn('Warning: <!-- LEAFLET_JS_PLACEHOLDER --> not found in app.html.');
  }
} else {
  console.warn('Warning: leaflet.js not found, skipping inlining.');
}

// 4. Inject data.json
if (appHtml.includes('<!-- DATA_PLACEHOLDER -->')) {
  // Compress data JSON slightly (remove extra indentation but keep structured)
  const minifiedData = JSON.stringify(data);
  appHtml = appHtml.replace('<!-- DATA_PLACEHOLDER -->', minifiedData);
  console.log('✔ injected data.json.');
} else {
  console.error('Error: <!-- DATA_PLACEHOLDER --> comment not found in app.html.');
  process.exit(1);
}

// 5. Write the compiled page. Satellite files (manifest, service worker,
// icons, vendor bundle) go alongside it so a demo build is self-sufficient.
const outDir = path.dirname(outputPath);
if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
fs.writeFileSync(outputPath, appHtml, 'utf8');
console.log(`✔ compiled self-contained page (${fs.statSync(outputPath).size} bytes).`);

// 5.5. Mirror to "New folder" — only for the real build
if (!isDemo && !argOf('--out')) {
  const newFolderDir = path.join(__dirname, '../New folder');
  const newFolderPath = path.join(newFolderDir, 'index.html');
  try {
    if (!fs.existsSync(newFolderDir)) fs.mkdirSync(newFolderDir, { recursive: true });
    fs.writeFileSync(newFolderPath, appHtml, 'utf8');
    console.log(`✔ mirrored to "New folder" (${fs.statSync(newFolderPath).size} bytes).`);
  } catch (err) {
    console.warn(`Warning: Could not write to "New folder": ${err.message}`);
  }
}

// 5.6. Copy the lazily-loaded SheetJS bundle next to the output
const vendorSrc = path.join(__dirname, 'vendor', 'xlsx.mini.min.js');
if (fs.existsSync(vendorSrc)) {
  const vendorDstDir = path.join(outDir, 'vendor');
  if (path.resolve(vendorDstDir) !== path.resolve(path.dirname(vendorSrc))) {
    if (!fs.existsSync(vendorDstDir)) fs.mkdirSync(vendorDstDir, { recursive: true });
    fs.copyFileSync(vendorSrc, path.join(vendorDstDir, 'xlsx.mini.min.js'));
    ['xlsx-LICENSE.txt', 'README.txt'].forEach(f => {
      const s = path.join(__dirname, 'vendor', f);
      if (fs.existsSync(s)) fs.copyFileSync(s, path.join(vendorDstDir, f));
    });
    console.log('✔ copied vendor/xlsx.mini.min.js to the output folder.');
  }
} else {
  console.warn('Warning: vendor/xlsx.mini.min.js missing — spreadsheet import will not load.');
}

// 5.7. Copy PWA icons next to the output
if (outDir !== __dirname) {
  ['icon-192.png', 'icon-512.png'].forEach(f => {
    const s = path.join(__dirname, f);
    if (fs.existsSync(s)) fs.copyFileSync(s, path.join(outDir, f));
  });
}

// 6. Write manifest.json
const manifestPath = path.join(outDir, 'manifest.json');
const manifestData = {
  "name": isDemo ? "Crete DMC Reservations Console (Demo)" : "Crete DMC Reservations Console",
  "short_name": "Reservations",
  "description": isDemo ? "Public demo — anonymised data" : "Crete DMC Reservations Console 2026",
  "start_url": "index.html",
  "display": "standalone",
  "background_color": "#faf8f5",
  "theme_color": "#171613",
  "icons": [
    {
      "src": "icon-192.png",
      "sizes": "192x192",
      "type": "image/png"
    },
    {
      "src": "icon-512.png",
      "sizes": "512x512",
      "type": "image/png"
    }
  ]
};
fs.writeFileSync(manifestPath, JSON.stringify(manifestData, null, 2), 'utf8');
console.log('✔ wrote manifest.json.');

// 7. Write sw.js
const swPath = path.join(outDir, 'sw.js');
// Bump CACHE_VERSION on every visual/behavioural change. The fetch handler is
// cache-first, so without a new cache name installed clients keep serving the
// previously cached index.html indefinitely.
const CACHE_VERSION = 'v2-stone-bronze';
const swContent = `const CACHE_NAME = 'reservations-console-${CACHE_VERSION}';

// Core shell — install fails if any of these cannot be cached.
const ASSETS = [
  'index.html',
  'manifest.json',
  'icon-192.png',
  'icon-512.png'
];

// Cached opportunistically so spreadsheet import still works offline. A miss
// here must not abort the install, hence the separate best-effort pass.
const OPTIONAL = [
  'vendor/xlsx.mini.min.js'
];

self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_NAME).then(cache => {
      return cache.addAll(ASSETS).then(() => {
        return Promise.all(OPTIONAL.map(url =>
          cache.add(url).catch(() => { /* optional asset unavailable */ })
        ));
      });
    })
  );
  self.skipWaiting();
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys().then(keys => {
      return Promise.all(
        keys.filter(key => key !== CACHE_NAME).map(key => caches.delete(key))
      );
    })
  );
  self.clients.claim();
});

self.addEventListener('fetch', event => {
  event.respondWith(
    caches.match(event.request).then(cachedResponse => {
      if (cachedResponse) {
        return cachedResponse;
      }
      return fetch(event.request).then(response => {
        if (response && response.status === 200 && response.type === 'basic') {
          const responseToCache = response.clone();
          caches.open(CACHE_NAME).then(cache => {
            cache.put(event.request, responseToCache);
          });
        }
        return response;
      });
    })
  );
});`;
fs.writeFileSync(swPath, swContent, 'utf8');
console.log('✔ wrote sw.js.');

// 8. Generate fallback placeholder icons if missing
const icon192Path = path.join(outDir, 'icon-192.png');
const icon512Path = path.join(outDir, 'icon-512.png');
const base64PngPlaceholder = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='; // 1x1 transparent PNG
if (!fs.existsSync(icon192Path)) {
  fs.writeFileSync(icon192Path, Buffer.from(base64PngPlaceholder, 'base64'));
  console.log('✔ generated fallback icon-192.png.');
}
if (!fs.existsSync(icon512Path)) {
  fs.writeFileSync(icon512Path, Buffer.from(base64PngPlaceholder, 'base64'));
  console.log('✔ generated fallback icon-512.png.');
}

console.log('--- Compilation Complete ---');
