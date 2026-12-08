import fs from 'node:fs';
import path from 'node:path';
import PptxGenJS from 'pptxgenjs';
import JSZip from 'jszip';

const ROOT = path.resolve(process.cwd());
const ASSETS_DIR = path.join(ROOT, 'presentation', 'assets');
const OUT_PPTX = path.join(ROOT, 'AI_Evolution_1950_2026.pptx');

const SLIDES = [
  {
    era: 'Cover',
    bg: 'F3F1EC',
    accent: '9A6B2F',
    kicker: '1950 — 2026  •  EXHIBITION',
    title: 'The Evolution of Artificial Intelligence',
    lead: 'From Alan Turing’s foundational question to autonomous agents and scientific discovery.',
    img: 'exhibit-00.png',
    plate: 'slide-00-cover.png',
    plateLabel: 'PLATE 00 · NEURAL CORE',
    isCover: true,
    notes:
      "Welcome everyone. Today we walk through a 76-year 3D exhibition tracing the evolution of Artificial Intelligence—from Alan Turing's 1950 theoretical question to the autonomous agentic systems reshaping software engineering and scientific discovery in 2025 and 2026."
  },
  {
    era: '1950',
    bg: 'F3F1EC',
    accent: '9A6B2F',
    kicker: '01  •  FOUNDATIONAL QUESTION',
    title: 'Can Machines Think?',
    lead: 'Alan Turing reframed intelligence from abstract philosophy into testable computation.',
    img: 'exhibit-01.png',
    plate: 'slide-01-turing.png',
    plateLabel: 'PLATE 01 · TURING ROTOR',
    scientists: [
      { img: 'scientists/turing.jpg', name: 'Alan Turing', role: '1950 Mind Paper' }
    ],
    layout: 'rows',
    rows: [
      { tag: '1950', title: 'Alan Turing', body: 'Posed the historic question in Computing Machinery and Intelligence.' },
      { tag: 'PARADIGM', title: 'Dawn of Intelligent Machines', body: 'Framed human thought as formal symbol manipulation.' },
      { tag: 'BENCHMARK', title: 'The Turing Test', body: 'Imitation Game evaluates indistinguishable human-like dialogue.' }
    ],
    notes:
      "In 1950, Alan Turing published 'Computing Machinery and Intelligence' in Mind. Rather than debating abstract definitions of consciousness, he proposed the Imitation Game—now called the Turing Test—asking whether a machine could converse indistinguishably from a human."
  },
  {
    era: '1956',
    bg: 'F2EFE9',
    accent: 'A16207',
    kicker: '02  •  SYMBOLIC AI ERA',
    title: 'Birth of Artificial Intelligence',
    lead: 'Logic, formal symbols, and list processing laid the first architectural foundations.',
    img: 'exhibit-02.png',
    plate: 'slide-02-symbolic.png',
    plateLabel: 'PLATE 02 · SYMBOLIC TREE',
    scientists: [
      { img: 'scientists/mccarthy.jpg', name: 'John McCarthy', role: 'Dartmouth • LISP 1958' }
    ],
    layout: 'rows',
    rows: [
      { tag: '1956 USA', title: 'Dartmouth Conference', body: 'Formally established AI as an academic scientific discipline.' },
      { tag: '1956–70', title: 'Symbolic AI Era', body: 'Modeled human reasoning through explicit symbols and rules.' },
      { tag: '1958', title: 'Birth of LISP', body: 'Created by John McCarthy as the foundational language of early AI.' }
    ],
    notes:
      "In the summer of 1956, John McCarthy, Marvin Minsky, Claude Shannon, and Nathaniel Rochester convened the Dartmouth Conference, officially coining 'Artificial Intelligence.' This launched the Symbolic AI era (1956–1970), powered by McCarthy's 1958 language LISP."
  },
  {
    era: '1959',
    bg: 'F1F2F4',
    accent: '1E4FD6',
    kicker: '03  •  EARLY BREAKTHROUGHS',
    title: 'Pioneers of Learning & Robotics',
    lead: 'Machines began playing games, solving proofs, conversing, and navigating rooms.',
    img: 'exhibit-03.png',
    plate: 'slide-03-pioneers.png',
    plateLabel: 'PLATE 03 · SHAKEY ROBOT',
    scientists: [
      { img: 'scientists/simon.jpg', name: 'Herbert A. Simon', role: 'GPS (1959)' },
      { img: 'scientists/weizenbaum.jpg', name: 'Joseph Weizenbaum', role: 'ELIZA (1966)' }
    ],
    layout: 'grid2',
    cells: [
      { tag: '1959', title: 'Machine Learning', desc: 'Term coined by Arthur Samuel for self-improving checkers.' },
      { tag: '1959', title: 'General Problem Solver', desc: 'Newell, Shaw & Simon’s means-ends reasoning engine.' },
      { tag: '1966', title: 'ELIZA Program', desc: 'Joseph Weizenbaum’s pioneering conversational therapist.' },
      { tag: '1966–72', title: 'Shakey the Robot', desc: 'First mobile robot to perceive rooms and plan actions.' }
    ],
    notes:
      "Between 1959 and 1966, pioneers proved machines could learn, reason, converse, and move: Arthur Samuel coined 'Machine Learning' with checkers; Newell, Shaw, and Simon built the General Problem Solver; Joseph Weizenbaum created ELIZA in 1966; and SRI built Shakey, the first mobile robot to reason about physical actions."
  },
  {
    era: '1970',
    bg: 'ECF1F5',
    accent: '2E6F8E',
    kicker: '04  •  FIRST AI WINTER',
    title: 'The First AI Winter',
    lead: 'Early optimism froze against 1970s hardware ceilings and mathematical bottlenecks.',
    img: 'exhibit-04.png',
    plate: 'slide-04-winter1.png',
    plateLabel: 'PLATE 04 · FIRST FREEZE',
    scientists: [
      { img: 'scientists/lighthill.jpg', name: 'Sir James Lighthill', role: '1973 UK Report' }
    ],
    layout: 'grid2x3',
    cells: [
      { tag: '01', title: 'Weak Compute', desc: '1970s processors lacked speed for complex inference.' },
      { tag: '02', title: 'Limited Memory', desc: 'Tight RAM ceilings blocked rich knowledge bases.' },
      { tag: '03', title: 'Knowledge Limits', desc: 'Human common sense resisted formal rules.' },
      { tag: '04', title: 'Brittle Edge Cases', desc: 'Systems broke on unexpected scenarios.' },
      { tag: '05', title: 'Search Explosion', desc: 'Combinatorial growth crippled search trees.' },
      { tag: '1973', title: 'UK Lighthill Report', desc: 'Government review slashed academic AI funding.' }
    ],
    notes:
      "By the 1970s, early optimism collided with hardware reality, causing the First AI Winter (1970–1980). Computers lacked processing speed and memory, human common-sense knowledge resisted formal rules, combinatorial explosion crippled search, and the 1973 UK Lighthill Report triggered major funding cuts."
  },
  {
    era: '1980s',
    bg: 'EEF3F0',
    accent: '1A6B4E',
    kicker: '05  •  THE COMEBACK',
    title: 'Revival & Expert Systems',
    lead: 'Narrow, high-value domain rules restored industrial confidence in AI.',
    img: 'exhibit-05.png',
    plate: 'slide-05-expert.png',
    plateLabel: 'PLATE 05 · MYCIN CORE',
    scientists: [
      { img: 'scientists/feigenbaum.jpg', name: 'Edward Feigenbaum', role: 'Stanford Expert Systems' }
    ],
    layout: 'rows',
    rows: [
      { tag: 'REVIVAL', title: 'Return of AI', body: 'Practical IF–THEN rule engines delivered commercial value.' },
      { tag: 'STANFORD', title: 'MYCIN System', body: 'Diagnosed blood infections and recommended antibiotic therapy.' },
      { tag: 'LIMIT', title: 'Key Bottleneck', body: 'Hand-crafted rules could not learn or adapt beyond narrow scopes.' }
    ],
    notes:
      "AI rebounded in the 1980s through Expert Systems—narrow IF–THEN rule engines tailored to high-value domains. Stanford's MYCIN proved computers could diagnose blood infections and recommend antibiotics accurately, though rigid hand-coded rules still could not learn or adapt outside narrow boundaries."
  },
  {
    era: '1987',
    bg: 'EDF0F4',
    accent: 'B84A39',
    kicker: '06  •  SECOND AI WINTER',
    title: 'The Second AI Winter',
    lead: 'As rulebases grew, specialized AI entered a steep decline under maintenance and hardware costs.',
    img: 'exhibit-06.png',
    plate: 'slide-06-winter2.png',
    plateLabel: 'PLATE 06 · STEEP DECLINE',
    layout: 'grid2',
    cells: [
      { tag: '01', title: 'Hard to Maintain', desc: 'Thousands of manual rules conflicted during updates.' },
      { tag: '02', title: 'Costly Hardware', desc: 'Specialized LISP machines lost to affordable PCs.' },
      { tag: '03', title: 'Limited Scalability', desc: 'Engineering effort exploded with domain size.' },
      { tag: '04', title: 'No Domain Transfer', desc: 'Knowledge could not generalize across fields.' }
    ],
    notes:
      "By the late 1980s, Expert Systems hit a wall, triggering the Second AI Winter. Represented here by the descending staircase, massive rulebases became brittle and costly to maintain, specialized LISP machines were undercut by faster personal computers, and knowledge failed to transfer across domains."
  },
  {
    era: '1990',
    bg: 'F1F3F8',
    accent: '1E4FD6',
    kicker: '07  •  STATISTICAL AI',
    title: 'Math, Data & Deep Blue',
    lead: 'Probability replaced hand-coded logic, fueled by the explosion of digital data.',
    img: 'exhibit-07.png',
    plate: 'slide-07-statistical.png',
    plateLabel: 'PLATE 07 · DEEP BLUE',
    scientists: [
      { img: 'scientists/kasparov.jpg', name: 'Garry Kasparov', role: '1997 Chess Champion' }
    ],
    layout: 'rows',
    rows: [
      { tag: '1990s', title: 'Statistical Shift', body: 'Embraced probability and mathematical learning from data.' },
      { tag: '1997', title: 'IBM Deep Blue', body: 'Defeated Garry Kasparov evaluating 200M moves per second.' },
      { tag: '2000–09', title: 'Digital Data Boom', body: 'Internet scale supplied massive training datasets.' }
    ],
    notes:
      "From 1990 to 2009, AI pivoted away from hand-written logic toward probability, statistics, and mathematical learning. In 1997, IBM Deep Blue evaluated 200 million positions per second to defeat World Chess Champion Garry Kasparov, and the 2000s internet boom supplied massive digital datasets."
  },
  {
    era: '2022',
    bg: 'F3F2F7',
    accent: '4338CA',
    kicker: '08  •  GENERATIVE AI',
    title: 'The GPT Revolution',
    lead: 'Scaled transformer models turned natural language into a universal computing interface.',
    img: 'exhibit-08.png',
    plate: 'slide-08-gpt.png',
    plateLabel: 'PLATE 08 · NEURAL SCALE',
    scientists: [
      { img: 'scientists/hinton.jpg', name: 'Geoffrey Hinton', role: 'Deep Learning Pioneer' },
      { img: 'scientists/altman.jpg', name: 'Sam Altman', role: 'OpenAI • ChatGPT' }
    ],
    layout: 'gpt',
    notes:
      "Building on transformer architectures, the GPT family scaled language modeling to unprecedented heights. When ChatGPT launched in November 2022, it reached 100 million monthly active users in just two months—outpacing TikTok (9 months) and Instagram (30 months) to ignite the mainstream Generative AI era."
  },
  {
    era: '2023',
    bg: 'F4F2F6',
    accent: '7E22CE',
    kicker: '09  •  MULTIMODAL & REASONING',
    title: 'Gemini & Beyond Text',
    lead: 'Models unified sight, sound, video synthesis, and deliberate step-by-step reasoning.',
    img: 'exhibit-09.png',
    plate: 'slide-09-multimodal.png',
    plateLabel: 'PLATE 09 · OPTICAL PRISM',
    scientists: [
      { img: 'scientists/hassabis.jpg', name: 'Demis Hassabis', role: 'Google DeepMind CEO' }
    ],
    layout: 'grid2',
    cells: [
      { tag: 'DEC 2023', title: 'Gemini Launch', desc: 'Native multimodality across text, vision, audio & code.' },
      { tag: '2024', title: 'Real-Time Voice', desc: 'Fluid, expressive low-latency spoken dialogue.' },
      { tag: 'THINKING', title: 'Reasoning Models', desc: 'Deliberate step-by-step problem verification.' },
      { tag: 'VIDEO', title: 'AI Video Synthesis', desc: 'Photorealistic motion for cinema & simulation.' }
    ],
    notes:
      "In December 2023, Google introduced Gemini as a natively multimodal model unifying text, image, audio, video, and code. Throughout 2024, AI leapt beyond text with fluid real-time voice conversations, deliberate test-time reasoning models, and photorealistic video generation for cinema and simulation."
  },
  {
    era: '2025–26',
    bg: 'F4F2EC',
    accent: '1A6B4E',
    kicker: '10  •  AGENTIC AI & SCIENCE',
    title: 'Autonomous Agents & Science',
    lead: 'AI evolved from answering prompts to planning tools, writing software, and accelerating discovery.',
    img: 'exhibit-10.png',
    plate: 'slide-10-agentic.png',
    plateLabel: 'PLATE 10 · AGENTIC HORIZON',
    scientists: [
      { img: 'scientists/feifeili.jpg', name: 'Fei-Fei Li', role: 'Stanford HAI • AI Index 2026' }
    ],
    layout: 'grid2',
    cells: [
      { tag: '2025', title: 'Chatbots → Agents', desc: 'Autonomous planning & AI-assisted software engineering.' },
      { tag: '2026', title: 'Agentic Adoption', desc: '88% org adoption; +280% growth in agentic job demand.' },
      { tag: 'SCIENCE', title: '80,150 AI Papers', desc: '+26% YoY surge across biology, weather & astronomy.' },
      { tag: 'STANFORD 2026', title: 'Jagged Frontier', desc: 'PhD-level theory speed; autonomous lab work still matures.' }
    ],
    notes:
      "2025 marked a decisive shift from passive chatbots to autonomous agents—transforming workflows and launching AI-assisted software engineering. In 2026, agentic AI reached 88% enterprise adoption with +280% job-demand growth, while Stanford's 2026 AI Index recorded ~80,150 natural-science AI papers (+26% YoY)—highlighting both massive scientific acceleration and the 'jagged frontier' before full lab autonomy."
  }
];

function addChrome(slide, idx, def) {
  slide.background = { color: def.bg };

  const segW = 1.09;
  const gap = 0.06;
  const startX = 0.7;
  for (let i = 0; i < SLIDES.length; i++) {
    const active = i <= idx;
    slide.addShape('rect', {
      x: startX + i * (segW + gap),
      y: 0.34,
      w: segW,
      h: i === idx ? 0.045 : 0.025,
      fill: { color: active ? def.accent : 'D6D3CD', transparency: active && i !== idx ? 45 : 0 },
      line: { width: 0 }
    });
  }

  slide.addText(`${String(idx + 1).padStart(2, '0')} / ${SLIDES.length}   ·   ${def.era.toUpperCase()}`, {
    x: 10.1,
    y: 0.48,
    w: 2.55,
    h: 0.28,
    align: 'right',
    fontFace: 'Segoe UI',
    fontSize: 9.5,
    bold: true,
    color: '7B8291'
  });

  slide.addShape('rect', {
    x: 0.7,
    y: 7.04,
    w: 11.93,
    h: 0.012,
    fill: { color: 'D6D3CD' },
    line: { width: 0 }
  });

  slide.addText('THE EVOLUTION OF ARTIFICIAL INTELLIGENCE (1950–2026)', {
    x: 0.7,
    y: 7.1,
    w: 7.5,
    h: 0.25,
    fontFace: 'Segoe UI',
    fontSize: 8.5,
    color: '7B8291'
  });
}

function addExhibitAndPlate(slide, def) {
  // Seamless 3D render on right
  slide.addImage({
    path: path.join(ASSETS_DIR, def.img),
    x: 6.55,
    y: 0.92,
    w: 6.08,
    h: 4.56
  });

  // Compact matted 3D Experiment Plate tucked neatly bottom-right
  if (def.plate) {
    slide.addShape('roundRect', {
      x: 10.65,
      y: 5.32,
      w: 1.98,
      h: 1.58,
      rectRadius: 0.05,
      fill: { color: 'FAF8F4' },
      line: { color: 'D6D3CD', width: 0.8 }
    });
    slide.addImage({
      path: path.join(ASSETS_DIR, def.plate),
      x: 10.73,
      y: 5.39,
      w: 1.82,
      h: 1.2
    });
    slide.addText(def.plateLabel, {
      x: 10.73,
      y: 6.62,
      w: 1.82,
      h: 0.24,
      fontFace: 'Segoe UI',
      fontSize: 7.5,
      bold: true,
      color: '4C5362'
    });
  }
}

function addScientistsStrip(slide, def, yPos) {
  if (!def.scientists || !def.scientists.length) return;
  def.scientists.forEach((s, i) => {
    const x = 0.7 + i * 2.75;
    slide.addImage({
      path: path.join(ASSETS_DIR, s.img),
      x,
      y: yPos,
      w: 0.46,
      h: 0.46,
      rounding: true
    });
    slide.addText(s.name, {
      x: x + 0.56,
      y: yPos,
      w: 2.1,
      h: 0.24,
      fontFace: 'Segoe UI',
      fontSize: 10,
      bold: true,
      color: '15171C'
    });
    slide.addText(s.role, {
      x: x + 0.56,
      y: yPos + 0.22,
      w: 2.1,
      h: 0.22,
      fontFace: 'Segoe UI',
      fontSize: 8.5,
      color: '7B8291'
    });
  });
}

function addHeader(slide, def) {
  slide.addShape('rect', {
    x: 0.7,
    y: 0.84,
    w: 0.34,
    h: 0.022,
    fill: { color: def.accent },
    line: { width: 0 }
  });
  slide.addText(def.kicker, {
    x: 1.14,
    y: 0.72,
    w: 4.8,
    h: 0.26,
    fontFace: 'Segoe UI',
    fontSize: 9.5,
    bold: true,
    color: def.accent
  });

  slide.addText(def.title, {
    x: 0.7,
    y: 1.04,
    w: 5.6,
    h: 0.96,
    fontFace: 'Georgia',
    fontSize: 30,
    color: '15171C',
    valign: 'top'
  });

  slide.addText(def.lead, {
    x: 0.7,
    y: 1.98,
    w: 5.4,
    h: 0.54,
    fontFace: 'Segoe UI',
    fontSize: 11.8,
    color: '4C5362',
    valign: 'top'
  });

  addScientistsStrip(slide, def, 2.58);
}

function buildCover(slide, def) {
  slide.addShape('rect', {
    x: 0.7,
    y: 1.48,
    w: 0.36,
    h: 0.025,
    fill: { color: def.accent },
    line: { width: 0 }
  });
  slide.addText(def.kicker, {
    x: 1.16,
    y: 1.36,
    w: 4.9,
    h: 0.28,
    fontFace: 'Segoe UI',
    fontSize: 10,
    bold: true,
    color: def.accent
  });

  slide.addText(def.title, {
    x: 0.7,
    y: 1.82,
    w: 5.7,
    h: 1.95,
    fontFace: 'Georgia',
    fontSize: 42,
    color: '15171C',
    valign: 'top'
  });

  slide.addText(def.lead, {
    x: 0.7,
    y: 3.85,
    w: 5.35,
    h: 0.85,
    fontFace: 'Segoe UI',
    fontSize: 15,
    color: '4C5362',
    valign: 'top'
  });

  slide.addShape('rect', { x: 0.7, y: 4.95, w: 5.85, h: 0.015, fill: { color: 'D6D3CD' }, line: { width: 0 } });
  slide.addText('Omar Abdelhalim Mohamed   ·   Nahda University in Beni Suef   ·   2026', {
    x: 0.7,
    y: 5.1,
    w: 5.85,
    h: 0.38,
    fontFace: 'Segoe UI',
    fontSize: 11.5,
    color: '4C5362'
  });
  slide.addShape('rect', { x: 0.7, y: 5.58, w: 5.85, h: 0.015, fill: { color: 'D6D3CD' }, line: { width: 0 } });

  addExhibitAndPlate(slide, def);
}

function buildContentSlide(pptx, slide, def) {
  addHeader(slide, def);
  addExhibitAndPlate(slide, def);

  const hasSci = def.scientists && def.scientists.length > 0;
  const contentTop = hasSci ? 3.2 : 2.86;

  if (def.layout === 'rows') {
    const rowH = hasSci ? 1.05 : 1.14;
    slide.addShape('rect', { x: 0.7, y: contentTop, w: 5.4, h: 0.014, fill: { color: 'D6D3CD' }, line: { width: 0 } });
    def.rows.forEach((r, i) => {
      const y = contentTop + i * rowH;
      slide.addText(r.tag, {
        x: 0.7,
        y: y + 0.14,
        w: 1.1,
        h: 0.3,
        fontFace: 'Segoe UI',
        fontSize: 9.2,
        bold: true,
        color: def.accent
      });
      slide.addText(`${r.title} — ${r.body}`, {
        x: 1.85,
        y: y + 0.12,
        w: 4.25,
        h: 0.78,
        fontFace: 'Segoe UI',
        fontSize: 11.8,
        color: '15171C',
        valign: 'top'
      });
      slide.addShape('rect', { x: 0.7, y: y + rowH - 0.02, w: 5.4, h: 0.014, fill: { color: 'D6D3CD' }, line: { width: 0 } });
    });
  } else if (def.layout === 'grid2') {
    const colW = 2.58;
    const gapX = 0.28;
    const rowH = hasSci ? 1.62 : 1.75;
    def.cells.forEach((c, i) => {
      const col = i % 2;
      const row = Math.floor(i / 2);
      const x = 0.7 + col * (colW + gapX);
      const y = contentTop + row * rowH;

      if (row === 0) {
        slide.addShape('rect', { x, y, w: colW, h: 0.014, fill: { color: 'D6D3CD' }, line: { width: 0 } });
      }
      slide.addText(`${c.tag}  ·  ${c.title}`, {
        x,
        y: y + 0.12,
        w: colW,
        h: 0.34,
        fontFace: 'Segoe UI',
        fontSize: 11.6,
        bold: true,
        color: '15171C'
      });
      slide.addText(c.desc, {
        x,
        y: y + 0.48,
        w: colW,
        h: 0.92,
        fontFace: 'Segoe UI',
        fontSize: 10.8,
        color: '4C5362',
        valign: 'top'
      });
      slide.addShape('rect', { x, y: y + rowH - 0.04, w: colW, h: 0.014, fill: { color: 'D6D3CD' }, line: { width: 0 } });
    });
  } else if (def.layout === 'grid2x3') {
    const colW = 2.58;
    const gapX = 0.28;
    const rowH = 1.15;
    def.cells.forEach((c, i) => {
      const col = i % 2;
      const row = Math.floor(i / 2);
      const x = 0.7 + col * (colW + gapX);
      const y = contentTop + row * rowH;

      if (row === 0) {
        slide.addShape('rect', { x, y, w: colW, h: 0.014, fill: { color: 'D6D3CD' }, line: { width: 0 } });
      }
      slide.addText(`${c.tag}  ·  ${c.title}`, {
        x,
        y: y + 0.08,
        w: colW,
        h: 0.28,
        fontFace: 'Segoe UI',
        fontSize: 11,
        bold: true,
        color: '15171C'
      });
      slide.addText(c.desc, {
        x,
        y: y + 0.38,
        w: colW,
        h: 0.64,
        fontFace: 'Segoe UI',
        fontSize: 10.2,
        color: '4C5362',
        valign: 'top'
      });
      slide.addShape('rect', { x, y: y + rowH - 0.03, w: colW, h: 0.014, fill: { color: 'D6D3CD' }, line: { width: 0 } });
    });
  } else if (def.layout === 'gpt') {
    slide.addText('100M', {
      x: 0.7,
      y: 3.16,
      w: 1.95,
      h: 0.78,
      fontFace: 'Georgia',
      fontSize: 40,
      color: def.accent
    });
    slide.addText('Users in 2 Months\nFastest Consumer Adoption in History', {
      x: 2.75,
      y: 3.22,
      w: 3.35,
      h: 0.68,
      fontFace: 'Segoe UI',
      fontSize: 11.5,
      bold: true,
      color: '15171C',
      valign: 'middle'
    });

    slide.addShape('rect', { x: 0.7, y: 4.02, w: 5.4, h: 0.014, fill: { color: 'D6D3CD' }, line: { width: 0 } });

    slide.addChart(
      pptx.ChartType.bar,
      [
        {
          name: 'Months to 100M Users',
          labels: ['Instagram', 'TikTok', 'ChatGPT'],
          values: [30, 9, 2]
        }
      ],
      {
        x: 0.65,
        y: 4.14,
        w: 5.5,
        h: 2.52,
        barDir: 'bar',
        chartColors: ['4338CA'],
        showLegend: false,
        showTitle: true,
        title: 'Months to Reach 100 Million Users (Lower = Faster)',
        titleColor: '4C5362',
        titleFontSize: 10,
        titleFontFace: 'Segoe UI',
        catAxisLabelColor: '15171C',
        catAxisLabelFontSize: 10.5,
        catAxisLabelFontFace: 'Segoe UI',
        valAxisLabelColor: '7B8291',
        valAxisLabelFontSize: 9.5,
        valGridLine: { color: 'E2DFD8', style: 'dash' },
        catGridLine: { style: 'none' },
        showValue: true,
        dataLabelColor: '15171C',
        dataLabelFontBold: true,
        dataLabelFontSize: 10.5
      }
    );
  }
}

function buildTimingXml(shapeIds) {
  if (!shapeIds.length) return '';

  let parNodes = '';
  shapeIds.forEach((spid, idx) => {
    const baseId = 4 + idx * 3;
    const delay = idx === 0 ? 0 : 100 * idx;
    const nodeType = idx === 0 ? 'afterEffect' : 'withEffect';
    parNodes += `
      <p:par>
        <p:cTn id="${baseId}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="${nodeType}">
          <p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>
          <p:childTnLst>
            <p:set>
              <p:cBhvr>
                <p:cTn id="${baseId + 1}" dur="1" fill="hold">
                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                </p:cTn>
                <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
                <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
              </p:cBhvr>
              <p:to><p:strVal val="visible"/></p:to>
            </p:set>
            <p:animEffect transition="in" filter="fade">
              <p:cBhvr>
                <p:cTn id="${baseId + 2}" dur="420"/>
                <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
              </p:cBhvr>
            </p:animEffect>
          </p:childTnLst>
        </p:cTn>
      </p:par>`;
  });

  return `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${parNodes}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:tnLst></p:timing>`;
}

function injectMorphAndTiming(xml, slideNumber) {
  let out = xml.replace(/<p:sld\b([^>]*)>/, (full, attrs) => {
    let nextAttrs = attrs;
    if (!nextAttrs.includes('xmlns:mc=')) {
      nextAttrs += ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
    }
    if (!nextAttrs.includes('xmlns:p159=')) {
      nextAttrs += ' xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main"';
    }
    return `<p:sld${nextAttrs}>`;
  });

  const spTreeMatch = out.match(/<p:spTree>[\s\S]*?<\/p:spTree>/);
  const shapeIds = [];
  if (spTreeMatch) {
    const idRegex = /<p:cNvPr\s+id="(\d+)"/g;
    let m;
    while ((m = idRegex.exec(spTreeMatch[0])) !== null) {
      const id = Number(m[1]);
      if (id > 1) shapeIds.push(id);
    }
  }
  const animatedIds = shapeIds.slice(14, 24);

  const transitionXml =
    slideNumber === 1
      ? `<p:transition spd="med"><p:fade/></p:transition>`
      : `<mc:AlternateContent><mc:Choice Requires="p159"><p:transition spd="med"><p159:morph option="byObject"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="med"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>`;

  const timingXml = buildTimingXml(animatedIds);

  if (out.includes('<p:extLst>')) {
    out = out.replace('<p:extLst>', `${transitionXml}${timingXml}<p:extLst>`);
  } else {
    out = out.replace('</p:sld>', `${transitionXml}${timingXml}</p:sld>`);
  }
  return out;
}

async function main() {
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.author = 'Omar Abdelhalim Mohamed';
  pptx.title = 'The Evolution of Artificial Intelligence (1950–2026)';
  pptx.subject = 'University Lecture — Evolution of AI & Robotics';

  SLIDES.forEach((def, idx) => {
    const slide = pptx.addSlide();
    addChrome(slide, idx, def);
    if (def.isCover) {
      buildCover(slide, def);
    } else {
      buildContentSlide(pptx, slide, def);
    }
    slide.addNotes(def.notes);
  });

  const rawBuffer = await pptx.write({ outputType: 'nodebuffer' });
  const zip = await JSZip.loadAsync(rawBuffer);

  for (let n = 1; n <= SLIDES.length; n++) {
    const slidePath = `ppt/slides/slide${n}.xml`;
    const file = zip.file(slidePath);
    if (!file) throw new Error(`Missing ${slidePath}`);
    const xml = await file.async('string');
    const enhanced = injectMorphAndTiming(xml, n);
    zip.file(slidePath, enhanced);
  }

  const finalBuf = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 }
  });

  fs.writeFileSync(OUT_PPTX, finalBuf);
  console.log(`Generated ${OUT_PPTX} (${(finalBuf.length / (1024 * 1024)).toFixed(2)} MB)`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
