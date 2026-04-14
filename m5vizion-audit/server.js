'use strict';

const express = require('express');
const multer  = require('multer');
const path    = require('path');
const fs      = require('fs');
const PptxGenJS = require('pptxgenjs');
const QRCode    = require('qrcode');
const Anthropic = require('@anthropic-ai/sdk');

const app  = express();
const PORT = process.env.PORT || 3000;

// ─── Multer ────────────────────────────────────────────────────────────────
const upload = multer({
  dest: path.join(__dirname, 'uploads'),
  limits: { fileSize: 15 * 1024 * 1024 }
});

// ─── Static & body ─────────────────────────────────────────────────────────
app.use(express.static(path.join(__dirname, 'public')));
app.use(express.json());

// ─── Anthropic (optional) ──────────────────────────────────────────────────
const anthropic = process.env.ANTHROPIC_API_KEY
  ? new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY })
  : null;

// ─── Sector content (Slide 3) ──────────────────────────────────────────────
const SECTOR_CARDS = {
  bijouterie: [
    { num: '01', title: 'Vitrine créations',      desc: 'Photos HD de vos pièces, zoom multi-angles et vidéos courtes — pour tomber amoureux avant d\'acheter.' },
    { num: '02', title: 'Prise de RDV en ligne',  desc: 'Calendrier intégré pour réserver une consultation bijoux en quelques clics, 24h/24, sans téléphone.' },
    { num: '03', title: 'Preuve sociale',          desc: 'Témoignages clients, notes Google, photos de clients portant vos créations : la confiance se voit.' }
  ],
  cosmetiques: [
    { num: '01', title: 'Transparence ingrédients', desc: 'Liste INCI lisible, origines des actifs, engagements éthiques — le client achète ce qu\'il comprend.' },
    { num: '02', title: 'Commande fluide',           desc: 'Panier simplifié, paiement en 1 clic, livraison offerte bien visible : zéro friction, zéro abandon.' },
    { num: '03', title: 'Avis & résultats',          desc: 'Photos avant/après, témoignages vérifiés, étoiles en page produit : la preuve avant la promesse.' }
  ],
  cafe: [
    { num: '01', title: 'Histoire torréfaction', desc: 'Origine des grains, processus de torréfaction, expertise racontée avec passion et photos de terrain.' },
    { num: '02', title: 'Commande facile',        desc: 'Abonnement café, click & collect, livraison rapide — tout disponible en 2 clics depuis la home.' },
    { num: '03', title: 'Crédibilité specialty',  desc: 'Labels, récompenses, scores SCA, partenaires sourceurs : montrez que vous êtes dans l\'élite.' }
  ],
  autre: [
    { num: '01', title: 'Vitrine savoir-faire', desc: 'Portfolio de réalisations, processus de travail et expertise mis en avant dès la première page.' },
    { num: '02', title: 'Action claire',          desc: 'Un seul bouton d\'appel à l\'action, bien visible, qui dit exactement quoi faire ensuite.' },
    { num: '03', title: 'Preuve sociale',         desc: 'Témoignages clients, partenaires reconnus, chiffres clés : tout ce qui rassure et convainc.' }
  ]
};

// ─── Colors ────────────────────────────────────────────────────────────────
const C = {
  DARK:       '0F0C07',
  GOLD:       'B8860B',
  GOLD_LIGHT: 'D4AF37',
  CREAM:      'FDFAF4',
  INK:        '1A1209',
  MUTED:      '7A6A50',
  WHITE:      'FFFFFF',
  GRAY_BG:    'F0EBE0',
  RED:        'DC2626',
  ORANGE:     'EA580C'
};

// ─── Anthropic: reformulate barriers ──────────────────────────────────────
async function reformulateBarriers(f1, f2, f3) {
  if (!anthropic) {
    return [
      { titre: shortTitle(f1), description: f1 },
      { titre: shortTitle(f2), description: f2 },
      { titre: shortTitle(f3), description: f3 }
    ];
  }
  try {
    const resp = await anthropic.messages.create({
      model: 'claude-haiku-4-5-20251001',
      max_tokens: 800,
      messages: [{
        role: 'user',
        content: `Tu es expert copywriting web. Reformule ces 3 freins en :
- titre : 5 mots MAX, percutant, commence par verbe ou nom
- description : 2 phrases MAX, langage simple, zéro jargon

Réponds UNIQUEMENT en JSON valide :
[{"titre":"...","description":"..."},{"titre":"...","description":"..."},{"titre":"...","description":"..."}]

Freins :
1. ${f1}
2. ${f2}
3. ${f3}`
      }]
    });
    const raw = resp.content[0].text.trim();
    const match = raw.match(/\[[\s\S]*\]/);
    return JSON.parse(match ? match[0] : raw);
  } catch (err) {
    console.error('Anthropic error:', err.message);
    return [
      { titre: shortTitle(f1), description: f1 },
      { titre: shortTitle(f2), description: f2 },
      { titre: shortTitle(f3), description: f3 }
    ];
  }
}

function shortTitle(str) {
  const words = str.trim().split(/\s+/);
  return words.slice(0, 5).join(' ') + (words.length > 5 ? '…' : '');
}

// ─── PPTX generation ──────────────────────────────────────────────────────
async function generatePptx({ boutique, url, ville, secteur, frein1, frein2, frein3, logoPath, screenshotPath, pagespeedPath }) {

  // QR Code (white on dark)
  const qrDataUrl = await QRCode.toDataURL(
    'https://calendly.com/zeshan-m5vizion/15-min-meeting-audit',
    { width: 240, margin: 2, color: { dark: '#' + C.INK, light: '#' + C.CREAM } }
  );

  // Reformulate barriers via AI
  const barriers = await reformulateBarriers(frein1, frein2, frein3);

  const cards = SECTOR_CARDS[secteur] || SECTOR_CARDS.autre;

  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE'; // 13.33" × 7.5"

  // ══════════════════════════════════════════════════════════════════════════
  // SLIDE 1 — COVER
  // ══════════════════════════════════════════════════════════════════════════
  const s1 = pptx.addSlide();
  s1.background = { color: C.DARK };

  // Top gold band
  s1.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.42, fill: { color: C.GOLD }, line: { type: 'none' } });
  // Bottom gold band
  s1.addShape(pptx.ShapeType.rect, { x: 0, y: 7.08, w: 13.33, h: 0.42, fill: { color: C.GOLD }, line: { type: 'none' } });

  // "M5 VIZION" in band
  s1.addText('M5 VIZION', { x: 0.35, y: 0.06, w: 3, h: 0.3, fontSize: 11, fontFace: 'Calibri', color: C.DARK, bold: true });

  // Logo client — top right
  if (logoPath) {
    s1.addImage({ path: logoPath, x: 10.7, y: 0.6, w: 2.2, h: 1.6 });
  } else {
    s1.addShape(pptx.ShapeType.rect, { x: 10.7, y: 0.6, w: 2.2, h: 1.6, fill: { type: 'none' }, line: { color: C.GOLD, width: 1.5, dashType: 'dash' } });
    s1.addText('LOGO\nCLIENT', { x: 10.7, y: 1.0, w: 2.2, h: 0.8, fontSize: 11, fontFace: 'Calibri', color: C.GOLD, align: 'center' });
  }

  // Tag line
  s1.addText('AUDIT SITE WEB — CONFIDENTIEL', {
    x: 0.8, y: 1.7, w: 9.5, h: 0.38,
    fontSize: 11, fontFace: 'Calibri', color: C.GOLD_LIGHT, bold: true, charSpacing: 3
  });

  // Main title
  s1.addText('Comment un site optimisé\npeut doubler vos ventes ?', {
    x: 0.8, y: 2.15, w: 10.2, h: 3.0,
    fontSize: 46, fontFace: 'Georgia', color: C.CREAM, bold: true
  });

  // Decorative gold line
  s1.addShape(pptx.ShapeType.rect, { x: 0.8, y: 5.4, w: 1.2, h: 0.05, fill: { color: C.GOLD }, line: { type: 'none' } });

  // Boutique + Ville
  s1.addText(`${boutique}  ·  ${ville}`, {
    x: 0.8, y: 5.65, w: 9, h: 0.55,
    fontSize: 20, fontFace: 'Calibri', color: C.GOLD_LIGHT, bold: true
  });

  // URL
  s1.addText(url, {
    x: 0.8, y: 6.2, w: 9, h: 0.38,
    fontSize: 12, fontFace: 'Calibri', color: C.MUTED
  });

  // ══════════════════════════════════════════════════════════════════════════
  // SLIDE 2 — ÉTAT ACTUEL (screenshots)
  // ══════════════════════════════════════════════════════════════════════════
  const s2 = pptx.addSlide();
  s2.background = { color: C.CREAM };

  // Top accent
  s2.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.07, fill: { color: C.GOLD }, line: { type: 'none' } });

  s2.addText('ÉTAT ACTUEL DE VOTRE SITE', {
    x: 0.5, y: 0.25, w: 12.33, h: 0.6,
    fontSize: 26, fontFace: 'Georgia', color: C.INK, bold: true, align: 'center'
  });
  s2.addText('Voici ce que vos visiteurs voient aujourd\'hui', {
    x: 0.5, y: 0.85, w: 12.33, h: 0.38,
    fontSize: 13, fontFace: 'Calibri', color: C.MUTED, align: 'center', italic: true
  });

  const BW = 6.0, BX_L = 0.45, BX_R = 6.9, BY = 1.42, BH_CHROME = 0.42, IMG_H = 4.9;

  // ── Left: screenshot ──
  s2.addText('PAGE D\'ACCUEIL', {
    x: BX_L, y: BY - 0.32, w: BW, h: 0.28,
    fontSize: 9, fontFace: 'Calibri', color: C.GOLD, bold: true, charSpacing: 2
  });
  addBrowserChrome(s2, pptx, BX_L, BY, BW, url);
  if (screenshotPath) {
    s2.addImage({ path: screenshotPath, x: BX_L, y: BY + BH_CHROME, w: BW, h: IMG_H });
  } else {
    addPlaceholder(s2, pptx, BX_L, BY + BH_CHROME, BW, IMG_H, 'Screenshot\nPage d\'accueil');
  }

  // ── Right: PageSpeed ──
  s2.addText('SCORE PAGESPEED', {
    x: BX_R, y: BY - 0.32, w: BW, h: 0.28,
    fontSize: 9, fontFace: 'Calibri', color: C.GOLD, bold: true, charSpacing: 2
  });
  addBrowserChrome(s2, pptx, BX_R, BY, BW, 'pagespeed.web.dev');
  if (pagespeedPath) {
    s2.addImage({ path: pagespeedPath, x: BX_R, y: BY + BH_CHROME, w: BW, h: IMG_H });
  } else {
    addPlaceholder(s2, pptx, BX_R, BY + BH_CHROME, BW, IMG_H, 'Capture PageSpeed\nInsights');
  }

  // Bottom note
  s2.addText('Clic droit sur l\'image → Remplacer l\'image  pour personnaliser chaque zone', {
    x: 0.5, y: 7.15, w: 12.33, h: 0.28,
    fontSize: 8.5, fontFace: 'Calibri', color: C.MUTED, align: 'center', italic: true
  });

  // ══════════════════════════════════════════════════════════════════════════
  // SLIDE 3 — CE QU'ON DOIT TROUVER
  // ══════════════════════════════════════════════════════════════════════════
  const s3 = pptx.addSlide();
  s3.background = { color: C.CREAM };
  s3.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.07, fill: { color: C.GOLD }, line: { type: 'none' } });

  s3.addText('CE QU\'ON DOIT TROUVER SUR VOTRE SITE', {
    x: 0.5, y: 0.22, w: 12.33, h: 0.65,
    fontSize: 26, fontFace: 'Georgia', color: C.INK, bold: true, align: 'center'
  });
  s3.addText(`Les 3 piliers essentiels pour ${boutique}`, {
    x: 0.5, y: 0.87, w: 12.33, h: 0.38,
    fontSize: 13, fontFace: 'Calibri', color: C.GOLD, align: 'center'
  });

  const CW = 3.85, CG = 0.28, CY = 1.45, CH = 5.6;
  const CX = [0.42, 0.42 + CW + CG, 0.42 + 2 * (CW + CG)];
  const cardFills = [C.GOLD, 'EDE8DC', C.INK];
  const cardTxtColor = [C.DARK, C.INK, C.CREAM];
  const cardDescColor = [C.DARK, C.MUTED, 'C8BC9E'];
  const numColor = [C.DARK, C.GOLD, C.GOLD_LIGHT];

  cards.forEach((card, i) => {
    s3.addShape(pptx.ShapeType.rect, {
      x: CX[i], y: CY, w: CW, h: CH,
      fill: { color: cardFills[i] },
      line: { type: 'none' }
    });
    // top accent stripe
    s3.addShape(pptx.ShapeType.rect, {
      x: CX[i], y: CY, w: CW, h: 0.08,
      fill: { color: i === 0 ? C.DARK : C.GOLD },
      line: { type: 'none' }
    });
    // big number
    s3.addText(card.num, {
      x: CX[i] + 0.18, y: CY + 0.28, w: 1.2, h: 0.85,
      fontSize: 52, fontFace: 'Georgia', color: numColor[i], bold: true, opacity: 0.35
    });
    // title
    s3.addText(card.title, {
      x: CX[i] + 0.2, y: CY + 1.4, w: CW - 0.4, h: 0.75,
      fontSize: 17, fontFace: 'Georgia', color: cardTxtColor[i], bold: true, align: 'center'
    });
    // separator
    s3.addShape(pptx.ShapeType.rect, {
      x: CX[i] + CW / 2 - 0.5, y: CY + 2.22, w: 1.0, h: 0.04,
      fill: { color: i === 2 ? C.GOLD : C.DARK },
      line: { type: 'none' }
    });
    // description
    s3.addText(card.desc, {
      x: CX[i] + 0.22, y: CY + 2.45, w: CW - 0.44, h: 2.8,
      fontSize: 12, fontFace: 'Calibri', color: cardDescColor[i],
      align: 'center', valign: 'top'
    });
  });

  // ══════════════════════════════════════════════════════════════════════════
  // SLIDE 4 — LES 3 FREINS
  // ══════════════════════════════════════════════════════════════════════════
  const s4 = pptx.addSlide();
  s4.background = { color: C.CREAM };
  s4.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.07, fill: { color: C.GOLD }, line: { type: 'none' } });

  s4.addText('LES 3 FREINS IDENTIFIÉS SUR VOTRE SITE', {
    x: 0.5, y: 0.2, w: 12.33, h: 0.65,
    fontSize: 26, fontFace: 'Georgia', color: C.INK, bold: true, align: 'center'
  });
  s4.addText(`Ce qui freine actuellement vos visiteurs sur ${boutique}`, {
    x: 0.5, y: 0.85, w: 12.33, h: 0.38,
    fontSize: 13, fontFace: 'Calibri', color: C.MUTED, align: 'center', italic: true
  });

  const BAR_COLORS = [C.RED, C.ORANGE, C.GOLD];
  const ROW_Y = [1.48, 3.2, 4.92];
  const ROW_H = 1.55;

  barriers.forEach((b, i) => {
    const ry = ROW_Y[i];
    const bc = BAR_COLORS[i];

    // Row background
    s4.addShape(pptx.ShapeType.rect, {
      x: 0.45, y: ry, w: 12.43, h: ROW_H,
      fill: { color: C.WHITE },
      line: { color: 'E0D8C8', width: 0.75 }
    });
    // Left color bar
    s4.addShape(pptx.ShapeType.rect, {
      x: 0.45, y: ry, w: 0.14, h: ROW_H,
      fill: { color: bc }, line: { type: 'none' }
    });
    // Priority badge background
    s4.addShape(pptx.ShapeType.rect, {
      x: 0.75, y: ry + 0.18, w: 1.15, h: 0.36,
      fill: { color: bc }, line: { type: 'none' }
    });
    s4.addText(`PRIORITÉ ${i + 1}`, {
      x: 0.75, y: ry + 0.18, w: 1.15, h: 0.36,
      fontSize: 7.5, fontFace: 'Calibri', color: C.WHITE, bold: true,
      align: 'center', valign: 'middle'
    });
    // Circle icon
    s4.addShape(pptx.ShapeType.ellipse, {
      x: 2.12, y: ry + 0.28, w: 0.62, h: 0.62,
      fill: { color: bc }, line: { type: 'none' }
    });
    s4.addText(`${i + 1}`, {
      x: 2.12, y: ry + 0.28, w: 0.62, h: 0.62,
      fontSize: 16, fontFace: 'Georgia', color: C.WHITE, bold: true,
      align: 'center', valign: 'middle'
    });
    // Barrier title
    s4.addText(b.titre, {
      x: 2.95, y: ry + 0.12, w: 9.65, h: 0.5,
      fontSize: 16, fontFace: 'Georgia', color: C.INK, bold: true, valign: 'middle'
    });
    // Barrier description
    s4.addText(b.description, {
      x: 2.95, y: ry + 0.68, w: 9.65, h: 0.72,
      fontSize: 12, fontFace: 'Calibri', color: C.MUTED, valign: 'top'
    });
  });

  // ══════════════════════════════════════════════════════════════════════════
  // SLIDE 5 — CTA
  // ══════════════════════════════════════════════════════════════════════════
  const s5 = pptx.addSlide();
  s5.background = { color: C.DARK };

  // Top gold band
  s5.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.42, fill: { color: C.GOLD }, line: { type: 'none' } });
  // Bottom gold band
  s5.addShape(pptx.ShapeType.rect, { x: 0, y: 7.08, w: 13.33, h: 0.42, fill: { color: C.GOLD }, line: { type: 'none' } });
  // "M5 VIZION" in top band
  s5.addText('M5 VIZION', { x: 0.35, y: 0.06, w: 3, h: 0.3, fontSize: 11, fontFace: 'Calibri', color: C.DARK, bold: true });

  // Badge "BONNE NOUVELLE"
  s5.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 0.72, w: 2.6, h: 0.42,
    fill: { color: C.GOLD }, line: { type: 'none' }
  });
  s5.addText('BONNE NOUVELLE', {
    x: 0.8, y: 0.72, w: 2.6, h: 0.42,
    fontSize: 10, fontFace: 'Calibri', color: C.DARK, bold: true,
    align: 'center', valign: 'middle', charSpacing: 1.5
  });

  // Main title
  s5.addText('Tout ce que vous venez\nde voir peut être corrigé.', {
    x: 0.8, y: 1.35, w: 8.6, h: 2.4,
    fontSize: 38, fontFace: 'Georgia', color: C.CREAM, bold: true
  });

  // Conclusion paragraph
  s5.addText(
    `Chez M5 Vizion, nous transformons les sites comme ${boutique} en véritables machines à convertir. ` +
    `Chaque frein identifié aujourd'hui devient une opportunité de croissance demain. ` +
    `Passons à l'action — 15 minutes suffisent pour poser les bases de votre transformation digitale.`,
    {
      x: 0.8, y: 3.95, w: 8.6, h: 1.55,
      fontSize: 13, fontFace: 'Calibri', color: 'C8BC9E', valign: 'top'
    }
  );

  // Separator
  s5.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 5.72, w: 8.6, h: 0.04,
    fill: { color: C.GOLD }, line: { type: 'none' }
  });

  // Contacts
  const contacts = [
    { icon: '✉', val: 'zeshan@m5vizion.com' },
    { icon: '✆', val: '+32 2 457 277' },
    { icon: '⊕', val: 'm5vizion.com/fr' }
  ];
  contacts.forEach((c, i) => {
    s5.addText(`${c.icon}  ${c.val}`, {
      x: 0.8, y: 5.9 + i * 0.38, w: 5, h: 0.35,
      fontSize: 13, fontFace: 'Calibri', color: C.GOLD_LIGHT
    });
  });

  // QR Code zone
  s5.addShape(pptx.ShapeType.rect, {
    x: 9.75, y: 0.72, w: 3.1, h: 3.1,
    fill: { color: C.CREAM }, line: { color: C.GOLD, width: 2 }
  });
  s5.addImage({ data: qrDataUrl, x: 9.9, y: 0.87, w: 2.8, h: 2.8 });

  s5.addText('Scanner pour prendre\nrendez-vous gratuitement', {
    x: 9.55, y: 4.0, w: 3.55, h: 0.65,
    fontSize: 10.5, fontFace: 'Calibri', color: C.MUTED,
    align: 'center', italic: true
  });
  s5.addText('15 min · Sans engagement', {
    x: 9.55, y: 4.62, w: 3.55, h: 0.38,
    fontSize: 11, fontFace: 'Calibri', color: C.GOLD_LIGHT,
    align: 'center', bold: true
  });

  // Generate buffer
  const buffer = await pptx.write('nodebuffer');
  return buffer;
}

// ─── Helper: fake browser chrome ──────────────────────────────────────────
function addBrowserChrome(slide, pptx, x, y, w, urlText) {
  slide.addShape(pptx.ShapeType.rect, {
    x, y, w, h: 0.42,
    fill: { color: 'E5E5E5' }, line: { color: 'C8C8C8', width: 0.5 }
  });
  // Traffic lights
  [['FF5F57', 0], ['FEBC2E', 0.21], ['28C840', 0.42]].forEach(([clr, dx]) => {
    slide.addShape(pptx.ShapeType.ellipse, {
      x: x + 0.12 + dx, y: y + 0.14, w: 0.13, h: 0.13,
      fill: { color: clr }, line: { type: 'none' }
    });
  });
  // URL bar
  slide.addShape(pptx.ShapeType.rect, {
    x: x + 0.86, y: y + 0.09, w: w - 1.1, h: 0.24,
    fill: { color: C.WHITE }, line: { color: 'DDDDDD', width: 0.5 }
  });
  slide.addText(urlText || '', {
    x: x + 0.91, y: y + 0.09, w: w - 1.2, h: 0.24,
    fontSize: 7, fontFace: 'Calibri', color: '777777', valign: 'middle'
  });
}

// ─── Helper: image placeholder ────────────────────────────────────────────
function addPlaceholder(slide, pptx, x, y, w, h, label) {
  slide.addShape(pptx.ShapeType.rect, {
    x, y, w, h,
    fill: { color: 'F0EBE0' },
    line: { color: C.GOLD, width: 1.5, dashType: 'dash' }
  });
  slide.addText(label, {
    x: x + 0.2, y: y + h / 2 - 0.5, w: w - 0.4, h: 0.65,
    fontSize: 13, fontFace: 'Calibri', color: C.MUTED, align: 'center', italic: true
  });
  slide.addText('clic droit → Remplacer l\'image', {
    x: x + 0.2, y: y + h / 2 + 0.2, w: w - 0.4, h: 0.35,
    fontSize: 9.5, fontFace: 'Calibri', color: 'AAAAAA', align: 'center', italic: true
  });
}

// ─── Route POST /generate ─────────────────────────────────────────────────
app.post('/generate',
  upload.fields([
    { name: 'logo',       maxCount: 1 },
    { name: 'screenshot', maxCount: 1 },
    { name: 'pagespeed',  maxCount: 1 }
  ]),
  async (req, res) => {
    const { boutique, url, ville, secteur, frein1, frein2, frein3 } = req.body;

    if (!boutique || !url || !ville || !secteur || !frein1 || !frein2 || !frein3) {
      return res.status(400).json({ error: 'Tous les champs obligatoires doivent être remplis.' });
    }

    const logoPath       = req.files?.logo?.[0]?.path       || null;
    const screenshotPath = req.files?.screenshot?.[0]?.path || null;
    const pagespeedPath  = req.files?.pagespeed?.[0]?.path  || null;

    try {
      const buf = await generatePptx({
        boutique, url, ville, secteur,
        frein1, frein2, frein3,
        logoPath, screenshotPath, pagespeedPath
      });

      const filename = `Audit-${boutique.replace(/[^a-zA-Z0-9]/g, '-')}-M5Vizion.pptx`;
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
      res.setHeader('Content-Disposition', `attachment; filename="${encodeURIComponent(filename)}"`);
      res.send(buf);
    } catch (err) {
      console.error('PPTX generation error:', err);
      res.status(500).json({ error: 'Erreur lors de la génération du PowerPoint.' });
    } finally {
      // Clean up uploaded temp files
      [logoPath, screenshotPath, pagespeedPath].forEach(p => {
        if (p) fs.unlink(p, () => {});
      });
    }
  }
);

// ─── Start ────────────────────────────────────────────────────────────────
if (!fs.existsSync(path.join(__dirname, 'uploads'))) {
  fs.mkdirSync(path.join(__dirname, 'uploads'));
}

app.listen(PORT, () => {
  console.log(`\n  M5 Vizion Audit Generator`);
  console.log(`  http://localhost:${PORT}`);
  console.log(`  ANTHROPIC_API_KEY: ${anthropic ? 'OK' : 'non definie (reformulation desactivee)'}\n`);
});
