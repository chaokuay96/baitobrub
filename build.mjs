// สร้างไฟล์สำหรับเผยแพร่: dist/ (ออนไลน์ GitHub Pages) และ dist-single/ (ไฟล์เดียว ใช้ออฟไลน์)
import { transform } from 'esbuild';
import { minify as minifyHtml } from 'html-minifier-terser';
import { createHash } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';

const SRC = 'src', OUT = 'dist', SINGLE = 'dist-single';
const read = (p) => fs.readFileSync(path.join(SRC, p), 'utf8');
const readBin = (p) => fs.readFileSync(path.join(SRC, p));
const hash = (d) => createHash('sha1').update(d).digest('hex').slice(0, 8);
const write = (dir, p, data) => { const f = path.join(dir, p); fs.mkdirSync(path.dirname(f), { recursive: true }); fs.writeFileSync(f, data); };

fs.rmSync(OUT, { recursive: true, force: true });
fs.rmSync(SINGLE, { recursive: true, force: true });

const cssSrc = read('styles.css');
const jsSrc = read('app.js');
const htmlSrc = read('index.html');
const xlsx = readBin('vendor/xlsx.mini.min.js');
// รูปทั้งหมดที่อ้างด้วย data-src="assets/..." ในหน้า (โหลดเมื่อจำเป็น) และไฟล์ฟอนต์
const assetFiles = [...htmlSrc.matchAll(/data-src="(assets\/[^"]+)"/g)].map((m) => m[1]);
const fontFiles = fs.readdirSync(path.join(SRC, 'fonts')).filter((f) => f.endsWith('.woff2')).map((f) => 'fonts/' + f);
const bins = Object.fromEntries([...assetFiles, ...fontFiles].map((f) => [f, readBin(f)]));
const named = (f) => f.replace(/(\.[a-z0-9]+)$/, `.${hash(bins[f])}$1`);
const mime = { '.jpg': 'image/jpeg', '.png': 'image/png', '.webp': 'image/webp', '.woff2': 'font/woff2' };
const swap = (text, mapFn) => Object.keys(bins).reduce((s, f) => s.split(f).join(mapFn(f)), text);

// รหัสเวอร์ชัน = แฮชของทุกไฟล์ต้นฉบับ (เปลี่ยนเมื่อมีการแก้ไฟล์ใดๆ)
const build = hash(cssSrc + jsSrc + htmlSrc + hash(xlsx) + Object.values(bins).map(hash).join(''));
const xlsxName = `vendor/xlsx.${hash(xlsx)}.js`;

// ---- ย่อ CSS / JS (ไม่แตะข้อความ CSS สำหรับหน้าพิมพ์ที่อยู่ใน JS — เป็นสตริง)
const css = (await transform(swap(cssSrc, (f) => '../' + named(f)), { loader: 'css', minify: true, charset: 'utf8' })).code;
const cssSingle = (await transform(swap(cssSrc, (f) => `data:${mime[path.extname(f)]};base64,${bins[f].toString('base64')}`), { loader: 'css', minify: true, charset: 'utf8' })).code;
const jsReady = (xlsxPath, mapFn) => swap(jsSrc, mapFn).replace("'__BUILD__'", `'${build}'`).replace("'__XLSX_SRC__'", `'${xlsxPath}'`);
const js = (await transform(jsReady(xlsxName, named), { minify: true, target: 'es2019', charset: 'utf8' })).code;
const cssName = `assets/app.${hash(css)}.css`, jsName = `assets/app.${hash(js)}.js`;

const htmlOpts = { collapseWhitespace: true, conservativeCollapse: true, removeComments: true, minifyCSS: false, minifyJS: false };

// ---- ออนไลน์ (GitHub Pages)
let html = htmlSrc.replace('href="styles.css"', `href="${cssName}"`).replace('src="app.js"', `src="${jsName}"`);
html = assetFiles.reduce((s, f) => s.split(`data-src="${f}"`).join(`data-src="${named(f)}"`), html);
write(OUT, 'index.html', await minifyHtml(html, htmlOpts));
write(OUT, cssName, css); write(OUT, jsName, js); write(OUT, xlsxName, xlsx);
for (const f of Object.keys(bins)) write(OUT, named(f), bins[f]);
write(OUT, 'fonts/LICENSE.txt', fs.readFileSync(path.join(SRC, 'fonts/LICENSE.txt')));
write(OUT, 'version.json', JSON.stringify({ build, time: new Date().toISOString() }));
write(OUT, '.nojekyll', '');

// ---- ไฟล์เดียว (ออฟไลน์) — ฝัง CSS/JS/ตัวอ่าน Excel/รูป QR ไว้ในไฟล์เดียว
const jsS = (await transform(jsReady('inline', (f) => `data:${mime[path.extname(f)]};base64,${bins[f].toString('base64')}`), { minify: true, target: 'es2019', charset: 'utf8' })).code;
let single = htmlSrc
  .replace(/<link rel="stylesheet" href="styles.css">/, () => `<style>${cssSingle}</style>`)
  .replace(/<script src="app.js" defer><\/script>/, () => `<script>${xlsx.toString('utf8').replace(/<\/script/g, '<\\/script')}</script><script>${jsS.replace(/<\/script/g, '<\\/script')}</script>`);
single = assetFiles.reduce((s, f) => s.split(`data-src="${f}"`).join(() => '').length ? s.replace(`data-src="${f}"`, () => `src="data:${mime[path.extname(f)]};base64,${bins[f].toString('base64')}"`) : s, single);
write(SINGLE, 'โปรแกรมพิมพ์ใบตอบรับ.html', await minifyHtml(single, htmlOpts));

const size = (f) => (fs.statSync(f).size / 1024).toFixed(1) + ' KB';
console.log('build', build);
for (const f of ['index.html', cssName, jsName, xlsxName, ...Object.keys(bins).map(named)]) console.log(' ', path.join(OUT, f), size(path.join(OUT, f)));
console.log('  ' + path.join(SINGLE, 'โปรแกรมพิมพ์ใบตอบรับ.html'), size(path.join(SINGLE, 'โปรแกรมพิมพ์ใบตอบรับ.html')));
