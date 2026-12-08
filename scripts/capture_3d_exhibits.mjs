import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';

const CHROME_PATHS = [
  'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
  'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe'
];

const browserExe = CHROME_PATHS.find((p) => fs.existsSync(p));
if (!browserExe) {
  throw new Error('No Chrome or Edge executable found for WebGL capture.');
}

const OUT_DIR = path.resolve(process.cwd(), 'presentation', 'assets');
fs.mkdirSync(OUT_DIR, { recursive: true });

for (let i = 0; i < 11; i++) {
  const num = String(i).padStart(2, '0');
  const outPng = path.join(OUT_DIR, `exhibit-${num}.png`);
  const url = `http://127.0.0.1:4173/index.html?capture=${i}`;
  const args = [
    '--headless=new',
    '--enable-webgl',
    '--ignore-gpu-blocklist',
    '--hide-scrollbars',
    '--window-size=1200,900',
    '--virtual-time-budget=2500',
    `--screenshot=${outPng}`,
    url
  ];
  execFileSync(browserExe, args, { stdio: 'ignore' });
  const size = fs.statSync(outPng).size;
  console.log(`Captured exhibit-${num}.png (${(size / 1024).toFixed(1)} KB)`);
}
