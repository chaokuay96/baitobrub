// ตรวจว่า "หน้าพิมพ์" (HTML+CSS ที่ส่งเข้าเครื่องพิมพ์) ไม่เปลี่ยนโดยไม่ตั้งใจ
// ใช้:  npm i -D playwright && npx playwright install chromium
//       npm run build && npm run test:print            (เทียบกับ tests/print-snapshot.json)
//       npm run test:print -- --update                 (ตั้งค่าเทียบใหม่ — ใช้เมื่อตั้งใจแก้หน้าพิมพ์)
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { chromium } from 'playwright';

const DIST = 'dist', SNAP = 'tests/print-snapshot.json', SAMPLE = 'tests/sample.xlsx';
const types = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.css': 'text/css', '.json': 'application/json', '.jpg': 'image/jpeg' };
const server = http.createServer((req, res) => {
  const u = decodeURIComponent(req.url.split('?')[0]);
  const f = path.join(DIST, u === '/' ? 'index.html' : u);
  if (!f.startsWith(DIST) || !fs.existsSync(f)) { res.writeHead(404); return res.end(); }
  res.writeHead(200, { 'content-type': types[path.extname(f)] || 'application/octet-stream' });
  fs.createReadStream(f).pipe(res);
}).listen(0);
const port = server.address().port;

const browser = await chromium.launch({ executablePath: process.env.CHROMIUM_PATH || undefined });
const page = await browser.newPage({ viewport: { width: 1250, height: 900 } });
await page.goto(`http://localhost:${port}/index.html`);
await page.setInputFiles('#file', SAMPLE);
await page.waitForFunction('D.length>0', null, { timeout: 20000 });

const out = {};
for (const mode of ['N', 'E']) {
  if (mode === 'E') { await page.click('label.mode'); await page.waitForTimeout(200); }
  for (const side of ['f', 'b']) {
    await page.evaluate((s) => pr([D[0], D[1]], s), side);
    await page.waitForTimeout(500);
    out[mode + side] = (await page.evaluate("document.getElementById('prframe').contentDocument.documentElement.outerHTML")).replace(/http:\/\/localhost:\d+\//g, 'http://HOST/');
    await page.evaluate("document.getElementById('prframe').remove()");
  }
}
await browser.close(); server.close();

if (process.argv.includes('--update') || !fs.existsSync(SNAP)) {
  fs.writeFileSync(SNAP, JSON.stringify(out, null, 1));
  console.log('บันทึก snapshot หน้าพิมพ์แล้ว →', SNAP);
} else {
  const old = JSON.parse(fs.readFileSync(SNAP, 'utf8'));
  const bad = Object.keys(out).filter((k) => out[k] !== old[k]);
  if (bad.length) { console.error('❌ หน้าพิมพ์เปลี่ยนไป:', bad.join(', '), '\nถ้าตั้งใจแก้ ให้รัน: npm run test:print -- --update (แล้วลองพิมพ์ทดสอบกับการ์ดจริงก่อน)'); process.exit(1); }
  console.log('✅ หน้าพิมพ์ตรงกับ snapshot ทั้ง 4 แบบ (ใบเหลือง/EMS × หน้า/หลัง)');
}
