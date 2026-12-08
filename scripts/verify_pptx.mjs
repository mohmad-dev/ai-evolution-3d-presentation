import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';

const PPTX_PATH = path.resolve(process.cwd(), 'AI_Evolution_1950_2026.pptx');

async function verify() {
  if (!fs.existsSync(PPTX_PATH)) {
    throw new Error(`Missing PPTX file: ${PPTX_PATH}`);
  }
  const buf = fs.readFileSync(PPTX_PATH);
  const zip = await JSZip.loadAsync(buf);

  const slideFiles = Object.keys(zip.files).filter((k) => !zip.files[k].dir && /^ppt\/slides\/slide\d+\.xml$/.test(k));
  const mediaFiles = Object.keys(zip.files).filter((k) => !zip.files[k].dir && /^ppt\/media\/.+\.(png|jpg|jpeg)$/i.test(k));
  const notesFiles = Object.keys(zip.files).filter((k) => !zip.files[k].dir && /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(k));

  console.log(`Slides: ${slideFiles.length}, Media: ${mediaFiles.length}, Notes: ${notesFiles.length}`);
  if (slideFiles.length !== 11) throw new Error(`Expected 11 slides, got ${slideFiles.length}`);
  if (mediaFiles.length < 11) throw new Error(`Expected at least 11 media files, got ${mediaFiles.length}`);
  if (notesFiles.length !== 11) throw new Error(`Expected 11 notes slides, got ${notesFiles.length}`);

  let morphCount = 0;
  let timingCount = 0;

  for (let n = 1; n <= 11; n++) {
    const xml = await zip.file(`ppt/slides/slide${n}.xml`).async('string');
    if (xml.includes('<p159:morph')) morphCount++;
    if (xml.includes('<p:timing>')) timingCount++;

    // Validate every spTgt spid exists in the slide's spTree
    const spIds = new Set([...xml.matchAll(/<p:cNvPr\s+id="(\d+)"/g)].map((m) => m[1]));
    const targets = [...xml.matchAll(/<p:spTgt\s+spid="(\d+)"/g)].map((m) => m[1]);
    for (const spid of targets) {
      if (!spIds.has(spid)) {
        throw new Error(`Slide ${n}: <p:spTgt spid="${spid}"> not found in <p:spTree>`);
      }
    }
  }

  // Basic XML sanity check across all .xml and .rels files
  const allXml = Object.keys(zip.files).filter((k) => k.endsWith('.xml') || k.endsWith('.rels'));
  for (const name of allXml) {
    const content = await zip.file(name).async('string');
    if (!content.trim().startsWith('<')) {
      throw new Error(`Malformed XML start in ${name}`);
    }
    // Check unescaped ampersands
    if (/&(?!(amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)/.test(content)) {
      throw new Error(`Unescaped ampersand found in ${name}`);
    }
  }

  console.log(`Verified OK: Morph transitions=${morphCount}/10 (slides 2..11), Timing trees=${timingCount}/11, XML files checked=${allXml.length}`);
}

verify().catch((err) => {
  console.error(err);
  process.exit(1);
});
