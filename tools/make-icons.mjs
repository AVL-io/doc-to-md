// Renders the app icon PNGs and favicon.ico (run once after editing an icon SVG; output is committed).
//   src/icons/icon.svg     master icon: rounded tile, used for the app icons and the page header
//   src/icons/favicon.svg  small-size variant drawn on a 16 px grid, used for the browser tab
import { chromium } from './playwright.mjs';
import fs from 'node:fs';

const master = fs.readFileSync('src/icons/icon.svg', 'utf8');
const small = fs.readFileSync('src/icons/favicon.svg', 'utf8');

// tile: 'rounded' keeps the transparent rounded corners; 'square' fills the whole canvas, for
// platforms that apply their own mask (Android maskable, iOS home screen).
// scale shrinks the page and badge so they stay inside the maskable safe zone (centre 80 %).
const outputs = [
  { file: 'icon-192.png', size: 192, svg: master },
  { file: 'icon-512.png', size: 512, svg: master },
  { file: 'icon-maskable-512.png', size: 512, svg: master, tile: 'square', scale: 0.8 },
  { file: 'apple-touch-icon.png', size: 180, svg: master, tile: 'square' },
  { file: 'favicon-16.png', size: 16, svg: small },
  { file: 'favicon-32.png', size: 32, svg: small },
  { file: 'favicon-48.png', size: 48, svg: master },
];

const browser = await chromium.launch();
const page = await browser.newPage({ deviceScaleFactor: 1 });
const png = {};
for (const { file, size, svg, tile = 'rounded', scale = 1 } of outputs) {
  await page.setViewportSize({ width: size, height: size });
  await page.setContent(`<html><body style="margin:0">${svg.replace('<svg ', `<svg width="${size}" height="${size}" `)}</body></html>`);
  await page.evaluate(({ tile, scale }) => {
    if (tile === 'square') document.getElementById('tile-clip')?.setAttribute('rx', '0');
    if (scale !== 1) document.getElementById('mark')?.setAttribute('transform', `translate(512 512) scale(${scale}) translate(-512 -512)`);
  }, { tile, scale });
  png[file] = await page.screenshot({ omitBackground: true, clip: { x: 0, y: 0, width: size, height: size } });
  if (!file.startsWith('favicon-')) fs.writeFileSync(`src/icons/${file}`, png[file]);
}
await browser.close();

// favicon.ico with PNG-compressed 16, 32 and 48 px images.
const sizes = [16, 32, 48];
const images = sizes.map((s) => png[`favicon-${s}.png`]);
const head = Buffer.alloc(6 + 16 * images.length);
head.writeUInt16LE(0, 0); head.writeUInt16LE(1, 2); head.writeUInt16LE(images.length, 4);
let offset = head.length;
images.forEach((img, i) => {
  const e = 6 + 16 * i;
  head.writeUInt8(sizes[i], e); head.writeUInt8(sizes[i], e + 1);
  head.writeUInt16LE(1, e + 4); head.writeUInt16LE(32, e + 6);
  head.writeUInt32LE(img.length, e + 8); head.writeUInt32LE(offset, e + 12);
  offset += img.length;
});
fs.writeFileSync('src/icons/favicon.ico', Buffer.concat([head, ...images]));
console.log('icons written');
