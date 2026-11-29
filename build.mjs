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
const qr = readBin('assets/qr.jpg');

// รหัสเวอร์ชัน = แฮชของทุกไฟล์ต้นฉบับ (เปลี่ยนเมื่อมีการแก้ไฟล์ใดๆ)
const build = hash(cssSrc + jsSrc + htmlSrc + hash(xlsx) + hash(qr));
const xlsxName = `vendor/xlsx.${hash(xlsx)}.js`;
const qrName = `assets/qr.${hash(qr)}.jpg`;

// ---- ย่อ CSS / JS (ไม่แตะข้อความ CSS สำหรับหน้าพิมพ์ที่อยู่ใน JS — เป็นสตริง)
const css = (await transform(cssSrc, { loader: 'css', minify: true, charset: 'utf8' })).code;
const jsReady = (xlsxPath) => jsSrc.replace("'__BUILD__'", `'${build}'`).replace("'__XLSX_SRC__'", `'${xlsxPath}'`);
const js = (await transform(jsReady(xlsxName), { minify: true, target: 'es2019', charset: 'utf8' })).code;
const cssName = `assets/app.${hash(css)}.css`, jsName = `assets/app.${hash(js)}.js`;

const htmlOpts = { collapseWhitespace: true, conservativeCollapse: true, removeComments: true, minifyCSS: false, minifyJS: false };

// ---- ออนไลน์ (GitHub Pages)
let html = htmlSrc.replace('href="styles.css"', `href="${cssName}"`).replace('src="app.js"', `src="${jsName}"`).replace('data-src="assets/qr.jpg"', `data-src="${qrName}"`);
write(OUT, 'index.html', await minifyHtml(html, htmlOpts));
write(OUT, cssName, css); write(OUT, jsName, js); write(OUT, xlsxName, xlsx); write(OUT, qrName, qr);
write(OUT, 'version.json', JSON.stringify({ build, time: new Date().toISOString() }));
write(OUT, '.nojekyll', '');

// ---- ไฟล์เดียว (ออฟไลน์) — ฝัง CSS/JS/ตัวอ่าน Excel/รูป QR ไว้ในไฟล์เดียว
const jsS = (await transform(jsReady('inline'), { minify: true, target: 'es2019', charset: 'utf8' })).code;
const qrData = 'data:image/jpeg;base64,' + qr.toString('base64');
let single = htmlSrc
  .replace(/<link rel="stylesheet" href="styles.css">/, () => `<style>${css}</style>`)
  .replace('data-src="assets/qr.jpg"', () => `src="${qrData}"`)
  .replace(/<script src="app.js" defer><\/script>/, () => `<script>${xlsx.toString('utf8').replace(/<\/script/g, '<\\/script')}</script><script>${jsS.replace(/<\/script/g, '<\\/script')}</script>`);
write(SINGLE, 'โปรแกรมพิมพ์ใบตอบรับ.html', await minifyHtml(single, htmlOpts));

const size = (f) => (fs.statSync(f).size / 1024).toFixed(1) + ' KB';
console.log('build', build);
for (const f of ['index.html', cssName, jsName, xlsxName, qrName]) console.log(' ', path.join(OUT, f), size(path.join(OUT, f)));
console.log('  ' + path.join(SINGLE, 'โปรแกรมพิมพ์ใบตอบรับ.html'), size(path.join(SINGLE, 'โปรแกรมพิมพ์ใบตอบรับ.html')));
