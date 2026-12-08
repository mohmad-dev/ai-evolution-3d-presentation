import fs from 'node:fs';
import path from 'node:path';

const OUT_DIR = path.resolve(process.cwd(), 'presentation', 'assets', 'scientists');
fs.mkdirSync(OUT_DIR, { recursive: true });

const TARGETS = [
  { file: 'turing.jpg', url: 'https://thumb.wikimedia.org/wikipedia/commons/thumb/c/ce/Alan_turing_header.jpg/330px-Alan_turing_header.jpg' },
  { file: 'mccarthy.jpg', url: 'https://thumb.wikimedia.org/wikipedia/commons/thumb/4/49/John_McCarthy_Stanford.jpg/330px-John_McCarthy_Stanford.jpg' },
  { file: 'simon.jpg', url: 'https://thumb.wikimedia.org/wikipedia/commons/thumb/4/4d/Herbert_Simon%2C_RIT_NandE_Vol13Num11_1981_Mar19_Complete.jpg/330px-Herbert_Simon%2C_RIT_NandE_Vol13Num11_1981_Mar19_Complete.jpg' },
  { file: 'weizenbaum.jpg', url: 'https://thumb.wikimedia.org/wikipedia/commons/thumb/f/fd/Weizenbaum_1982.jpg/330px-Weizenbaum_1982.jpg' },
  { file: 'lighthill.jpg', url: 'https://upload.wikimedia.org/wikipedia/en/b/b3/Lighthill_3.jpeg' },
  { file: 'feigenbaum.jpg', url: 'https://thumb.wikimedia.org/wikipedia/commons/thumb/c/c3/27._Dr._Edward_A._Feigenbaum_1994-1997.jpg/330px-27._Dr._Edward_A._Feigenbaum_1994-1997.jpg' },
  { file: 'kasparov.jpg', url: 'https://thumb.wikimedia.org/wikipedia/commons/thumb/b/b9/Garri_Kasparow_%2818776605665%29_%28cropped%29_2.jpg/330px-Garri_Kasparow_%2818776605665%29_%28cropped%29_2.jpg' },
  { file: 'hinton.jpg', url: 'https://thumb.wikimedia.org/wikipedia/commons/thumb/8/82/Geoffrey_Hinton_in_2026.jpg/330px-Geoffrey_Hinton_in_2026.jpg' },
  { file: 'altman.jpg', url: 'https://thumb.wikimedia.org/wikipedia/commons/thumb/5/5a/Meeting_with_Masayoshi_Son_and_Sam_Altman_%28February_3%2C_2025%29_%283x4_cropped_on_Altman%29.jpg/330px-Meeting_with_Masayoshi_Son_and_Sam_Altman_%28February_3%2C_2025%29_%283x4_cropped_on_Altman%29.jpg' },
  { file: 'hassabis.jpg', url: 'https://thumb.wikimedia.org/wikipedia/commons/thumb/2/2b/Demis_Hassabis%2C_2024_Nobel_Prize_Laureate_in_Chemistry_7_%28cropped%29.jpg/330px-Demis_Hassabis%2C_2024_Nobel_Prize_Laureate_in_Chemistry_7_%28cropped%29.jpg' },
  { file: 'feifeili.jpg', url: 'https://thumb.wikimedia.org/wikipedia/commons/thumb/c/c7/Fei-Fei_Li_at_AI_for_Good_2017.jpg/330px-Fei-Fei_Li_at_AI_for_Good_2017.jpg' }
];

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function fetchWithRetry(url) {
  for (let attempt = 1; attempt <= 2; attempt++) {
    const res = await fetch(url, {
      headers: { 'User-Agent': 'AIHistoryUniversityDeck/1.0 (https://localhost)' }
    });
    if (res.ok) {
      return Buffer.from(await res.arrayBuffer());
    }
    if (attempt === 1) await sleep(1500);
    else throw new Error(`HTTP ${res.status} for ${url}`);
  }
}

async function main() {
  let okCount = 0;
  for (const t of TARGETS) {
    const dest = path.join(OUT_DIR, t.file);
    try {
      const buf = await fetchWithRetry(t.url);
      if (buf.length < 4096) throw new Error(`Too small (${buf.length} bytes)`);
      fs.writeFileSync(dest, buf);
      okCount++;
      console.log(`OK  ${t.file} (${(buf.length / 1024).toFixed(1)} KB)`);
    } catch (err) {
      console.error(`ERR ${t.file}: ${err.message}`);
    }
    await sleep(450);
  }
  console.log(`Downloaded ${okCount}/${TARGETS.length} portraits.`);
}

main();
