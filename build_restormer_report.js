const pptxgen = require('C:/Users/asvin/AppData/Local/Temp/opencode/pptxgen/node_modules/pptxgenjs');

const pptx = new pptxgen();
pptx.layout = 'LAYOUT_WIDE';
pptx.author = 'Asvinth';
pptx.subject = 'KLA image denoising and restoration';
pptx.title = 'RestormerSR-Based Image Restoration';
pptx.company = 'KLA Hackathon 2026';
pptx.lang = 'en-US';
pptx.theme = {
  headFontFace: 'Arial',
  bodyFontFace: 'Arial',
  lang: 'en-US'
};

const W = 13.333;
const H = 7.5;
const C = {
  navy: '0A1633',
  navy2: '10234A',
  ink: '10213D',
  slate: '50617A',
  muted: '7B8AA3',
  paper: 'F7F9FC',
  white: 'FFFFFF',
  cyan: '29D3C2',
  blue: '4A8CFF',
  lilac: '9A8CFF',
  coral: 'FF7D67',
  amber: 'FFC857',
  mint: 'DDF7F3',
  line: 'D9E1EE',
  paleBlue: 'EAF1FF',
  paleCoral: 'FFF0EC',
  paleAmber: 'FFF6DC'
};

const shadow = { type: 'outer', color: '071126', blur: 2, angle: 45, distance: 1, opacity: 0.16 };
const noLine = { color: 'FFFFFF', transparency: 100 };

function addBg(slide, dark = false) {
  slide.background = { color: dark ? C.navy : C.paper };
  if (dark) {
    slide.addShape(pptx.ShapeType.arc, { x: 10.7, y: -0.7, w: 3.5, h: 3.5, adjustPoint: 0.25, line: { color: C.cyan, transparency: 75, width: 1.2 }, rotate: 18 });
    slide.addShape(pptx.ShapeType.arc, { x: 11.1, y: -0.3, w: 2.5, h: 2.5, line: { color: C.blue, transparency: 60, width: 1 }, rotate: 18 });
  } else {
    slide.addShape(pptx.ShapeType.arc, { x: 11.3, y: 6.0, w: 2.3, h: 2.3, line: { color: C.blue, transparency: 83, width: 1.1 }, rotate: 18 });
  }
}

function addHeader(slide, n, title, subtitle, dark = false) {
  const main = dark ? C.white : C.ink;
  const sub = dark ? 'B8C6DE' : C.slate;
  slide.addText(String(n).padStart(2, '0'), { x: 0.62, y: 0.45, w: 0.55, h: 0.25, fontFace: 'Arial', fontSize: 12, bold: true, color: C.cyan, margin: 0, charSpacing: 2 });
  slide.addText(title, { x: 1.28, y: 0.36, w: 8.6, h: 0.52, fontFace: 'Arial', fontSize: 28, bold: true, color: main, margin: 0, fit: 'shrink' });
  if (subtitle) slide.addText(subtitle, { x: 1.3, y: 0.94, w: 9.6, h: 0.28, fontSize: 10.5, color: sub, margin: 0, fit: 'shrink' });
}

function addFooter(slide, dark = false, label = 'KLA HACKATHON 2026') {
  slide.addText(label, { x: 0.64, y: 7.16, w: 3.4, h: 0.16, fontSize: 7.5, bold: true, charSpacing: 1.3, color: dark ? '7F92B4' : '91A0B6', margin: 0 });
}

function text(slide, value, x, y, w, h, opts = {}) {
  slide.addText(value, { x, y, w, h, margin: 0, fit: 'shrink', fontFace: opts.fontFace || 'Arial', fontSize: opts.fontSize || 14, color: opts.color || C.ink, bold: opts.bold || false, italic: opts.italic || false, align: opts.align || 'left', valign: opts.valign || 'mid', breakLine: false, paraSpaceAfterPt: opts.paraSpaceAfterPt || 0, charSpacing: opts.charSpacing || 0, bullet: opts.bullet, transparency: opts.transparency });
}

function card(slide, x, y, w, h, opts = {}) {
  slide.addShape(pptx.ShapeType.roundRect, { x, y, w, h, rectRadius: 0.08, fill: { color: opts.fill || C.white, transparency: opts.transparency || 0 }, line: { color: opts.line || (opts.fill || C.white), transparency: opts.line ? 0 : 100, width: opts.lineWidth || 1 }, shadow: opts.shadow === false ? undefined : shadow });
}

function pill(slide, value, x, y, w, fill, color = C.navy) {
  slide.addShape(pptx.ShapeType.roundRect, { x, y, w, h: 0.32, rectRadius: 0.08, fill: { color: fill }, line: noLine });
  text(slide, value, x, y + 0.03, w, 0.23, { fontSize: 9, bold: true, color, align: 'center' });
}

function dot(slide, x, y, r, fill, line = fill) {
  slide.addShape(pptx.ShapeType.ellipse, { x, y, w: r, h: r, fill: { color: fill }, line: { color: line, width: 1 } });
}

function metricCard(slide, x, y, w, h, label, value, accent, dark = false, note = '') {
  card(slide, x, y, w, h, { fill: dark ? C.navy2 : C.white, line: dark ? '28416F' : C.line });
  text(slide, label.toUpperCase(), x + 0.22, y + 0.2, w - 0.44, 0.2, { fontSize: 9, bold: true, color: dark ? 'A8B8D3' : C.muted, charSpacing: 1.1 });
  text(slide, value, x + 0.22, y + 0.52, w - 0.44, 0.62, { fontSize: 28, bold: true, color: accent });
  if (note) text(slide, note, x + 0.22, y + h - 0.39, w - 0.44, 0.2, { fontSize: 9, color: dark ? 'B8C6DE' : C.slate });
}

function sectionLabel(slide, value, x, y, w, dark = false) {
  text(slide, value.toUpperCase(), x, y, w, 0.18, { fontSize: 9, bold: true, color: dark ? C.cyan : C.blue, charSpacing: 1.4 });
}

function arrow(slide, x1, y1, x2, y2, color = C.cyan, width = 1.4) {
  slide.addShape(pptx.ShapeType.line, { x: x1, y: y1, w: x2 - x1, h: y2 - y1, line: { color, width, beginArrowType: 'none', endArrowType: 'triangle' } });
}

function addNotes(slide, lines) {
  slide.addNotes(lines.join('\n'));
}

// 1. Cover
{
  const s = pptx.addSlide(); addBg(s, true);
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: W, h: H, fill: { color: C.navy }, line: noLine });
  // Pixel motif
  for (let r = 0; r < 6; r++) for (let c = 0; c < 9; c++) {
    const fills = [C.cyan, C.blue, C.lilac, C.coral];
    const fill = fills[(r * 3 + c) % fills.length];
    const t = 65 + ((r + c) % 4) * 7;
    s.addShape(pptx.ShapeType.roundRect, { x: 8.55 + c * 0.34, y: 1.25 + r * 0.34, w: 0.23, h: 0.23, rectRadius: 0.03, fill: { color: fill, transparency: t }, line: noLine });
  }
  s.addShape(pptx.ShapeType.arc, { x: 8.1, y: 0.75, w: 4.6, h: 4.6, line: { color: C.cyan, transparency: 72, width: 1.4 }, rotate: 20 });
  s.addShape(pptx.ShapeType.arc, { x: 8.85, y: 1.5, w: 3.1, h: 3.1, line: { color: C.blue, transparency: 45, width: 1 }, rotate: 20 });
  text(s, 'KLA AI HACKATHON 2026', 0.72, 0.72, 4.5, 0.22, { fontSize: 11, bold: true, color: C.cyan, charSpacing: 1.8 });
  text(s, 'RestormerSR-Based\nImage Restoration', 0.68, 1.54, 7.1, 1.25, { fontSize: 34, bold: true, color: C.white });
  text(s, 'Denoising + 2x super-resolution for grayscale degraded images', 0.72, 3.12, 6.3, 0.42, { fontSize: 16, color: 'C2D0E6' });
  pill(s, 'MY MODEL CONTRIBUTION', 0.72, 4.18, 2.12, C.cyan, C.navy);
  text(s, 'Official Restormer backbone  |  HR residual refinement  |  EMA + TTA', 0.72, 4.78, 6.9, 0.28, { fontSize: 12, color: 'A8B8D3' });
  text(s, 'Prepared by Asvinth', 0.72, 6.62, 3.1, 0.24, { fontSize: 11, bold: true, color: C.white });
  text(s, 'Team model report with comparative scores', 0.72, 6.92, 4.4, 0.2, { fontSize: 9.5, color: '8EA1C2' });
  addNotes(s, ['Source: kla-model (15).ipynb and the team reference report output.pptx.']);
}

// 2. Problem
{
  const s = pptx.addSlide(); addBg(s); addHeader(s, 1, 'Problem Understanding', 'Restoration must recover clean structure, not simply make the image sharper.'); addFooter(s);
  sectionLabel(s, 'Task', 0.72, 1.55, 1.2);
  text(s, 'Restore a noisy, low-resolution grayscale image into a clean high-resolution output.', 0.72, 1.83, 4.7, 0.74, { fontSize: 22, bold: true, color: C.ink });
  text(s, 'The model learns a 2x LR -> HR mapping while suppressing Gaussian-like noise and preserving edges.', 0.72, 2.75, 4.55, 0.55, { fontSize: 13, color: C.slate });
  sectionLabel(s, 'Degradation stack', 6.05, 1.55, 2.2);
  const items = [['01', 'Noise', 'Gaussian / sensor noise', C.coral], ['02', 'Low resolution', '2x downsampling', C.blue], ['03', 'Target quality', 'Fidelity + structure', C.cyan]];
  items.forEach((it, i) => {
    const x = 6.05 + i * 2.25;
    card(s, x, 2.0, 1.92, 2.4, { fill: C.white, line: C.line });
    dot(s, x + 0.22, 2.22, 0.34, it[3]); text(s, it[0], x + 0.22, 2.27, 0.34, 0.16, { fontSize: 8, bold: true, color: C.white, align: 'center' });
    text(s, it[1], x + 0.22, 2.85, 1.48, 0.3, { fontSize: 15, bold: true });
    text(s, it[2], x + 0.22, 3.35, 1.42, 0.46, { fontSize: 11, color: C.slate });
  });
  card(s, 6.05, 4.9, 6.05, 1.0, { fill: C.navy, line: C.navy });
  text(s, 'Objective', 6.34, 5.16, 1.0, 0.2, { fontSize: 11, bold: true, color: C.cyan });
  text(s, 'Maximize PSNR and SSIM without hallucinating detail or destroying real structure.', 7.45, 5.1, 4.3, 0.38, { fontSize: 14, bold: true, color: C.white });
  addNotes(s, ['The competition task is grayscale 2x LR-to-HR restoration with denoising.', 'The reference deck reports a weighted PSNR + SSIM + LPIPS evaluation; this notebook reports PSNR and SSIM on validation.']);
}

// 3. Contract
{
  const s = pptx.addSlide(); addBg(s, true); addHeader(s, 2, 'Input / Output Contract', 'The shape contract is fixed throughout training and inference.', true);
  metricCard(s, 0.72, 1.7, 2.35, 1.6, 'Input', '128 x 128', C.cyan, true, 'single-channel noisy LR');
  metricCard(s, 3.38, 1.7, 2.35, 1.6, 'Output', '256 x 256', C.blue, true, 'single-channel restored HR');
  metricCard(s, 6.04, 1.7, 2.35, 1.6, 'Scale', '2x', C.coral, true, 'learned HR reconstruction');
  metricCard(s, 8.70, 1.7, 2.35, 1.6, 'Range', '[0, 1]', C.amber, true, 'clamp only at output');
  arrow(s, 3.08, 2.48, 3.32, 2.48, C.cyan); arrow(s, 5.74, 2.48, 5.98, 2.48, C.cyan); arrow(s, 8.40, 2.48, 8.64, 2.48, C.cyan);
  sectionLabel(s, 'Important preprocessing rule', 0.72, 4.08, 3.2, true);
  card(s, 0.72, 4.43, 5.2, 1.35, { fill: C.navy2, line: '28416F' });
  text(s, 'Do not clip noisy inputs before the model sees them.', 1.02, 4.75, 4.45, 0.32, { fontSize: 19, bold: true, color: C.white });
  text(s, 'The noisy LR arrays can extend outside [0, 1]. The notebook sanitizes NaN/Inf values and clamps predictions after inference.', 1.02, 5.2, 4.4, 0.36, { fontSize: 11, color: 'B8C6DE' });
  sectionLabel(s, 'Data format', 6.65, 4.08, 2, true);
  text(s, '.npy arrays  ->  float32 tensor  ->  [B, 1, H, W]', 6.65, 4.55, 4.75, 0.35, { fontSize: 18, bold: true, color: C.white });
  text(s, 'The same paired format is used for training, validation, and submission generation.', 6.65, 5.1, 4.7, 0.35, { fontSize: 12, color: 'B8C6DE' });
  addFooter(s, true);
}

// 4. Dataset
{
  const s = pptx.addSlide(); addBg(s); addHeader(s, 3, 'Dataset & Preprocessing', 'Paired arrays make the restoration objective directly supervised.'); addFooter(s);
  const stats = [['3,200', 'training samples', C.cyan], ['320', 'validation samples', C.blue], ['1 channel', 'grayscale', C.coral]];
  stats.forEach((v, i) => { metricCard(s, 0.72 + i * 2.0, 1.55, 1.72, 1.28, v[1], v[0], v[2], false); });
  sectionLabel(s, 'Preparation path', 0.72, 3.45, 2.2);
  const flow = [
    ['paired .npy', 'noisy LR + GT', C.paleBlue],
    ['sanitize', 'NaN / Inf safe', C.paleCoral],
    ['augment', 'flip + rotation', C.paleAmber],
    ['crop', 'progressive LR patches', C.mint],
    ['tensor', 'float32 batches', C.paleBlue]
  ];
  flow.forEach((v, i) => { const x = 0.72 + i * 2.35; card(s, x, 3.86, 1.92, 1.24, { fill: v[2], shadow: false }); text(s, v[0], x + 0.16, 4.12, 1.58, 0.24, { fontSize: 13, bold: true }); text(s, v[1], x + 0.16, 4.52, 1.58, 0.25, { fontSize: 10.5, color: C.slate }); if (i < flow.length - 1) arrow(s, x + 1.94, 4.48, x + 2.22, 4.48, C.blue, 1.1); });
  card(s, 0.72, 5.72, 11.15, 0.65, { fill: C.ink, line: C.ink, shadow: false });
  text(s, 'Training pair alignment is preserved: every spatial transform is applied consistently to LR and GT.', 1.0, 5.93, 10.5, 0.22, { fontSize: 13, bold: true, color: C.white });
  addNotes(s, ['Dataset counts are taken from the team report; the notebook performs paired file discovery and validation splitting.', 'The notebook explicitly keeps noisy inputs unclipped and applies consistent paired augmentation.']);
}

// 5. Team comparison
{
  const s = pptx.addSlide(); addBg(s, true); addHeader(s, 4, 'Where My Model Fits', 'RestormerSR adds a pretrained transformer restoration backbone to the team model set.', true); addFooter(s, true);
  text(s, 'Reported validation / evaluation snapshots', 0.72, 1.55, 4.6, 0.3, { fontSize: 17, bold: true, color: C.white });
  text(s, 'Higher is better for both PSNR and SSIM. The source notebooks and splits should be aligned before declaring a final winner.', 0.72, 1.95, 6.7, 0.28, { fontSize: 11, color: 'A8B8D3' });
  const rows = [
    ['Bicubic', 'baseline', 22.9112, 0.5568, C.muted],
    ['NAFNetSR', 'team reference', 26.39, 0.7552, C.lilac],
    ['SCUNetSR', 'team reference', 27.28, 0.7826, C.coral],
    ['RestormerSR', 'my notebook', 27.8333, 0.7647, C.cyan]
  ];
  const maxP = 30;
  rows.forEach((r, i) => {
    const y = 2.72 + i * 0.75;
    text(s, r[0], 0.72, y, 1.45, 0.24, { fontSize: 13, bold: r[0] === 'RestormerSR', color: C.white });
    text(s, r[1], 2.13, y + 0.02, 1.35, 0.19, { fontSize: 9, color: '8EA1C2' });
    s.addShape(pptx.ShapeType.roundRect, { x: 3.62, y: y + 0.04, w: 4.2, h: 0.18, rectRadius: 0.04, fill: { color: '23385E' }, line: noLine });
    s.addShape(pptx.ShapeType.roundRect, { x: 3.62, y: y + 0.04, w: 4.2 * r[2] / maxP, h: 0.18, rectRadius: 0.04, fill: { color: r[4] }, line: noLine });
    text(s, r[2].toFixed(4) + ' dB', 8.08, y - 0.01, 1.15, 0.25, { fontSize: 12, bold: true, color: r[4] });
    s.addShape(pptx.ShapeType.roundRect, { x: 9.55, y: y + 0.04, w: 2.2, h: 0.18, rectRadius: 0.04, fill: { color: '23385E' }, line: noLine });
    s.addShape(pptx.ShapeType.roundRect, { x: 9.55, y: y + 0.04, w: 2.2 * r[3], h: 0.18, rectRadius: 0.04, fill: { color: r[4] }, line: noLine });
    text(s, r[3].toFixed(4), 11.92, y - 0.01, 0.72, 0.25, { fontSize: 12, bold: true, color: r[4], align: 'right' });
  });
  text(s, 'PSNR', 6.98, 2.28, 0.8, 0.18, { fontSize: 9, bold: true, color: '8EA1C2', align: 'right' });
  text(s, 'SSIM', 10.88, 2.28, 0.8, 0.18, { fontSize: 9, bold: true, color: '8EA1C2', align: 'right' });
  card(s, 0.72, 6.15, 11.15, 0.6, { fill: C.navy2, line: '28416F', shadow: false });
  text(s, 'Takeaway', 1.0, 6.34, 1.0, 0.18, { fontSize: 10, bold: true, color: C.cyan });
  text(s, 'RestormerSR is the strongest PSNR result in the recorded notebook snapshots; SCUNetSR remains stronger on SSIM in the team reference report.', 2.15, 6.28, 8.9, 0.26, { fontSize: 11, color: C.white });
}

// 6. Architecture overview
{
  const s = pptx.addSlide(); addBg(s); addHeader(s, 5, 'RestormerSR Architecture', 'A pretrained LR restoration backbone followed by a learnable HR correction head.'); addFooter(s);
  const boxes = [
    ['Noisy LR', '1 x 128 x 128', C.paleCoral, C.coral],
    ['Restormer', 'LR feature extraction', C.paleBlue, C.blue],
    ['HR head', 'upsample + RRDB', C.mint, C.cyan],
    ['Global residual', 'bicubic + correction', C.paleAmber, C.amber],
    ['Clean HR', '1 x 256 x 256', C.ink, C.white]
  ];
  boxes.forEach((b, i) => { const x = 0.72 + i * 2.42; card(s, x, 2.1, 1.92, 1.55, { fill: b[2], line: b[2], shadow: false }); dot(s, x + 0.2, 2.34, 0.24, b[3]); text(s, b[0], x + 0.2, 2.78, 1.5, 0.3, { fontSize: 14, bold: true, color: i === 4 ? C.white : C.ink }); text(s, b[1], x + 0.2, 3.23, 1.5, 0.22, { fontSize: 10, color: i === 4 ? 'D7E3F6' : C.slate }); if (i < boxes.length - 1) arrow(s, x + 1.95, 2.88, x + 2.28, 2.88, i === 3 ? C.coral : C.blue); });
  // residual branch
  card(s, 4.98, 4.58, 2.0, 0.82, { fill: C.white, line: C.line, shadow: false });
  text(s, 'Pretrained weights', 5.22, 4.78, 1.55, 0.2, { fontSize: 12, bold: true });
  text(s, 'Gaussian gray denoising', 5.22, 5.06, 1.55, 0.18, { fontSize: 9.5, color: C.slate });
  arrow(s, 5.95, 4.5, 5.95, 3.72, C.coral, 1.2);
  sectionLabel(s, 'Design principle', 8.18, 4.6, 2.0);
  text(s, 'Let the network learn only the correction that bicubic interpolation cannot provide.', 8.18, 4.94, 3.28, 0.72, { fontSize: 18, bold: true, color: C.ink });
  addNotes(s, ['Architecture summary from the notebook: Restormer operates at LR resolution; the output is a bicubic identity plus a learned HR correction scaled by residual_gamma.']);
}

// 7. Backbone
{
  const s = pptx.addSlide(); addBg(s, true); addHeader(s, 6, 'Backbone: Official Restormer', 'The backbone is warm-started from the official Gaussian grayscale denoising checkpoint.', true); addFooter(s, true);
  sectionLabel(s, 'Configuration', 0.72, 1.55, 1.6, true);
  const config = [['Feature dim', '48'], ['Transformer blocks', '[4, 6, 6, 8]'], ['Attention heads', '[1, 2, 4, 8]'], ['Layer norm', 'BiasFree']];
  config.forEach((v, i) => { const x = 0.72 + (i % 2) * 3.05; const y = 1.98 + Math.floor(i / 2) * 1.08; card(s, x, y, 2.62, 0.78, { fill: C.navy2, line: '28416F', shadow: false }); text(s, v[0], x + 0.18, y + 0.17, 2.2, 0.18, { fontSize: 9.5, color: 'A8B8D3', bold: true }); text(s, v[1], x + 0.18, y + 0.4, 2.2, 0.2, { fontSize: 15, color: C.white, bold: true }); });
  sectionLabel(s, 'Transfer learning path', 7.25, 1.55, 2.5, true);
  const path = [['checkpoint', C.lilac], ['LR restoration', C.blue], ['HR correction', C.cyan]];
  path.forEach((v, i) => { const x = 7.25 + i * 1.52; dot(s, x, 2.25, 0.42, v[1]); text(s, String(i + 1), x, 2.36, 0.42, 0.15, { fontSize: 9, bold: true, color: C.white, align: 'center' }); text(s, v[0], x - 0.22, 2.86, 0.88, 0.34, { fontSize: 10.5, bold: true, color: C.white, align: 'center' }); if (i < path.length - 1) arrow(s, x + 0.5, 2.46, x + 1.34, 2.46, C.cyan); });
  card(s, 7.25, 4.05, 4.75, 1.45, { fill: C.navy2, line: '28416F' });
  text(s, 'Why this helps', 7.55, 4.33, 1.5, 0.2, { fontSize: 12, bold: true, color: C.cyan });
  text(s, 'The pretrained representation already knows how to remove noise. Fine-tuning then adapts the backbone and the new HR head to the 2x restoration task.', 7.55, 4.72, 4.05, 0.52, { fontSize: 13, color: C.white });
  pill(s, 'CVPR 2022 ORAL', 0.72, 5.58, 1.45, C.cyan, C.navy);
  text(s, 'Official upstream architecture loaded from swz30/Restormer.', 2.45, 5.63, 5.8, 0.2, { fontSize: 11, color: 'B8C6DE' });
}

// 8. HR head
{
  const s = pptx.addSlide(); addBg(s); addHeader(s, 7, 'The 2x HR Adaptation', 'The notebook separates pretrained LR restoration from task-specific HR reconstruction.'); addFooter(s);
  sectionLabel(s, 'Head components', 0.72, 1.5, 2.0);
  const blocks = [
    ['1', 'Upsampling', 'bilinear x2 by default\nor ICNR PixelShuffle', C.blue],
    ['2', 'RRDB refinement', 'ESRGAN-style residual\nHR feature correction', C.cyan],
    ['3', 'Residual gate', 'learnable gamma\ncontrols correction size', C.coral]
  ];
  blocks.forEach((b, i) => { const x = 0.72 + i * 2.36; card(s, x, 1.95, 2.0, 2.0, { fill: C.white, line: C.line }); dot(s, x + 0.22, 2.2, 0.38, b[3]); text(s, b[0], x + 0.22, 2.31, 0.38, 0.15, { fontSize: 10, bold: true, color: C.white, align: 'center' }); text(s, b[1], x + 0.22, 2.83, 1.55, 0.25, { fontSize: 15, bold: true }); text(s, b[2], x + 0.22, 3.28, 1.52, 0.45, { fontSize: 10.5, color: C.slate }); });
  card(s, 8.05, 1.95, 3.82, 2.0, { fill: C.ink, line: C.ink });
  text(s, 'Forward equation', 8.38, 2.25, 2.4, 0.22, { fontSize: 11, bold: true, color: C.cyan });
  text(s, 'output = bicubic(input)\n       + gamma x correction', 8.38, 2.74, 3.05, 0.72, { fontSize: 18, bold: true, color: C.white });
  text(s, 'A stable identity path protects low-frequency structure while the learned branch targets missing detail.', 8.38, 3.64, 3.05, 0.25, { fontSize: 10.5, color: 'B8C6DE' });
  sectionLabel(s, 'Why it is practical', 0.72, 4.72, 2.2);
  const notes = ['Pretrained weights transfer directly at LR resolution.', 'The HR head is the only new task-specific part.', 'The global residual starts from a strong bicubic baseline.'];
  notes.forEach((v, i) => { dot(s, 0.76, 5.18 + i * 0.42, 0.12, [C.blue, C.cyan, C.coral][i]); text(s, v, 1.02, 5.12 + i * 0.42, 7.3, 0.22, { fontSize: 13, color: C.ink }); });
}

// 9. Training
{
  const s = pptx.addSlide(); addBg(s, true); addHeader(s, 8, 'Training Recipe', 'Progressive crops keep the compute budget stable while the model learns larger context.', true); addFooter(s, true);
  sectionLabel(s, 'Progressive curriculum', 0.72, 1.5, 2.5, true);
  const stages = [['32', 'batch 16', C.lilac], ['48', 'batch 12', C.blue], ['64', 'batch 8', C.cyan], ['96', 'batch 6', C.amber], ['128', 'batch 4', C.coral]];
  stages.forEach((v, i) => { const x = 0.72 + i * 2.15; const y = 2.15 + (i % 2) * 0.08; card(s, x, y, 1.73, 1.45, { fill: C.navy2, line: '28416F', shadow: false }); text(s, 'STAGE ' + (i + 1), x + 0.18, y + 0.18, 1.3, 0.16, { fontSize: 8.5, bold: true, color: 'A8B8D3', charSpacing: 1 }); text(s, v[0], x + 0.18, y + 0.52, 0.8, 0.42, { fontSize: 26, bold: true, color: v[2] }); text(s, 'LR patch', x + 0.93, y + 0.64, 0.55, 0.16, { fontSize: 9, color: 'B8C6DE' }); text(s, v[1], x + 0.18, y + 1.08, 1.35, 0.18, { fontSize: 10.5, bold: true, color: C.white }); if (i < stages.length - 1) arrow(s, x + 1.76, y + 0.72, x + 2.05, y + 0.72, C.cyan, 1.1); });
  sectionLabel(s, 'Optimization safeguards', 0.72, 4.52, 2.7, true);
  const safeguards = [['fp16', 'Accelerate mixed precision'], ['EMA', 'evaluate smoothed weights'], ['Top-k SWA', 'average best checkpoints'], ['DDP', '2 x NVIDIA T4 training']];
  safeguards.forEach((v, i) => { const x = 0.72 + (i % 2) * 3.1; const y = 4.95 + Math.floor(i / 2) * 0.72; dot(s, x, y + 0.04, 0.18, [C.cyan, C.blue, C.coral, C.amber][i]); text(s, v[0], x + 0.35, y, 0.85, 0.2, { fontSize: 12, bold: true, color: C.white }); text(s, v[1], x + 1.15, y, 1.65, 0.2, { fontSize: 10, color: 'A8B8D3' }); });
  addNotes(s, ['Competition preset: progressive LR patches [32, 48, 64, 96, 128] with batch sizes [16, 12, 8, 6, 4].', 'Training uses Accelerate with fp16 and detected GPU count; the notebook was run on 2x T4.']);
}

// 10. Loss
{
  const s = pptx.addSlide(); addBg(s); addHeader(s, 9, 'Loss & Regularization', 'The final competition preset keeps the objective simple and adds a small frequency-domain term.'); addFooter(s);
  sectionLabel(s, 'Objective mix', 0.72, 1.5, 1.7);
  const parts = [['Charbonnier', 0.78, C.cyan], ['FFT loss', 0.16, C.coral], ['Other', 0.06, C.line]];
  let x = 0.72; parts.forEach((p) => { const w = 5.4 * p[1]; s.addShape(pptx.ShapeType.rect, { x, y: 2.03, w, h: 0.52, fill: { color: p[2] }, line: noLine }); x += w; });
  parts.forEach((p, i) => { const px = 0.72 + (i === 0 ? 0 : i === 1 ? 4.95 : 5.72); dot(s, px, 2.95, 0.14, p[2]); text(s, p[0] + '  ' + (i === 0 ? '1.00' : i === 1 ? '0.02' : '0.00'), px + 0.25, 2.88, 1.35, 0.2, { fontSize: 11, bold: true }); });
  card(s, 7.0, 1.75, 4.87, 1.42, { fill: C.ink, line: C.ink });
  text(s, 'Final preset', 7.32, 2.02, 1.3, 0.2, { fontSize: 11, bold: true, color: C.cyan });
  text(s, 'L = 1.0 x Charbonnier + 0.02 x FFT', 7.32, 2.46, 4.1, 0.32, { fontSize: 18, bold: true, color: C.white });
  text(s, 'Stable pixel fidelity with a light spectral constraint.', 7.32, 2.9, 3.9, 0.2, { fontSize: 10.5, color: 'B8C6DE' });
  sectionLabel(s, 'Why this choice', 0.72, 4.15, 2.0);
  const why = [['Charbonnier', 'robust pixel-level restoration'], ['FFT auxiliary', 'encourages frequency consistency'], ['EMA evaluation', 'reduces checkpoint noise']];
  why.forEach((v, i) => { const y = 4.62 + i * 0.58; card(s, 0.72, y, 5.4, 0.4, { fill: [C.paleBlue, C.paleCoral, C.mint][i], shadow: false }); text(s, v[0], 0.95, y + 0.1, 1.28, 0.18, { fontSize: 11, bold: true }); text(s, v[1], 2.45, y + 0.1, 3.2, 0.18, { fontSize: 11, color: C.slate }); });
  text(s, 'The notebook also supports L1, SSIM, Sobel, custom-data mixing, and optional TTA behind configuration flags.', 7.0, 4.48, 4.45, 0.74, { fontSize: 17, bold: true, color: C.ink });
}

// 11. Inference
{
  const s = pptx.addSlide(); addBg(s, true); addHeader(s, 10, 'Inference Pipeline', 'Full-image inference is the default; overlap tiling is available as a defensive fallback.', true); addFooter(s, true);
  const flow = [['.npy', 'load float32', C.lilac], ['TTA', '8-way self-ensemble', C.blue], ['RestormerSR', 'full image / tile', C.cyan], ['clamp', '[0, 1]', C.amber], ['.npy', 'save prediction', C.coral]];
  flow.forEach((v, i) => { const x = 0.72 + i * 2.38; card(s, x, 2.0, 1.92, 1.38, { fill: C.navy2, line: '28416F', shadow: false }); dot(s, x + 0.2, 2.22, 0.25, v[2]); text(s, v[0], x + 0.2, 2.72, 1.5, 0.22, { fontSize: 14, bold: true, color: C.white }); text(s, v[1], x + 0.2, 3.04, 1.46, 0.18, { fontSize: 9.5, color: 'B8C6DE' }); if (i < flow.length - 1) arrow(s, x + 1.94, 2.69, x + 2.26, 2.69, C.cyan, 1.1); });
  sectionLabel(s, '8-way self-ensemble', 0.72, 4.35, 2.2, true);
  const tta = ['none', 'hflip', 'vflip', 'rot90', 'rot180', 'rot270', 'rot90 + flip', 'rot270 + flip'];
  tta.forEach((v, i) => { const x = 0.72 + (i % 4) * 1.75; const y = 4.82 + Math.floor(i / 4) * 0.68; pill(s, v, x, y, 1.4, i === 0 ? C.cyan : '20375F', i === 0 ? C.navy : C.white); });
  card(s, 8.45, 4.5, 3.42, 1.35, { fill: C.navy2, line: '28416F', shadow: false });
  text(s, 'Fallback path', 8.75, 4.78, 1.45, 0.18, { fontSize: 11, bold: true, color: C.cyan });
  text(s, 'Gaussian-weighted overlap tiles for images larger than the configured tile size.', 8.75, 5.14, 2.72, 0.43, { fontSize: 11, color: C.white });
}

// 12. Evaluation
{
  const s = pptx.addSlide(); addBg(s); addHeader(s, 11, 'Evaluation Protocol', 'Metrics are computed against the paired clean target after full-image inference.'); addFooter(s);
  const metrics = [['PSNR', 'dB', 'pixel fidelity', C.blue], ['SSIM', '0-1', 'structural similarity', C.cyan], ['MSE', 'lower', 'error source for PSNR', C.coral]];
  metrics.forEach((m, i) => { const x = 0.72 + i * 2.2; card(s, x, 1.7, 1.87, 1.48, { fill: C.white, line: C.line }); text(s, m[0], x + 0.2, 1.98, 1.4, 0.28, { fontSize: 20, bold: true, color: m[3] }); text(s, m[1], x + 0.2, 2.45, 1.4, 0.18, { fontSize: 10, bold: true, color: C.ink }); text(s, m[2], x + 0.2, 2.75, 1.42, 0.2, { fontSize: 9.5, color: C.slate }); });
  card(s, 7.46, 1.7, 4.4, 1.48, { fill: C.ink, line: C.ink });
  text(s, 'Notebook measurement', 7.76, 1.98, 2.0, 0.18, { fontSize: 11, bold: true, color: C.cyan });
  text(s, 'Bicubic and RestormerSR are evaluated on the same validation loader.', 7.76, 2.4, 3.6, 0.36, { fontSize: 14, bold: true, color: C.white });
  sectionLabel(s, 'Metric formulas', 0.72, 4.0, 1.8);
  const formulas = [['PSNR', '20 log10(1 / sqrt(MSE))'], ['SSIM', 'windowed luminance + contrast + structure'], ['Comparison', 'average over validation images']];
  formulas.forEach((f, i) => { const y = 4.46 + i * 0.63; text(s, f[0], 0.72, y, 1.2, 0.2, { fontSize: 12, bold: true, color: [C.blue, C.cyan, C.coral][i] }); text(s, f[1], 2.0, y, 6.3, 0.2, { fontSize: 13, color: C.ink }); });
  card(s, 9.05, 4.25, 2.82, 1.8, { fill: C.paleAmber, line: C.paleAmber, shadow: false });
  text(s, 'Metric note', 9.35, 4.55, 1.3, 0.18, { fontSize: 11, bold: true, color: C.ink });
  text(s, 'The team deck also tracks LPIPS / DISTS. Those values are not present in my notebook output, so they are not fabricated here.', 9.35, 4.95, 2.2, 0.7, { fontSize: 11, color: C.slate });
}

// 13. Results
{
  const s = pptx.addSlide(); addBg(s, true); addHeader(s, 12, 'Headline Results', 'Final baseline comparison recorded in the notebook.', true); addFooter(s, true);
  metricCard(s, 0.72, 1.65, 2.4, 1.65, 'PSNR', '27.8333 dB', C.cyan, true, '+4.9221 dB vs bicubic');
  metricCard(s, 3.45, 1.65, 2.4, 1.65, 'SSIM', '0.7647', C.blue, true, '+0.2079 vs bicubic');
  metricCard(s, 6.18, 1.65, 2.4, 1.65, 'Bicubic PSNR', '22.9112 dB', C.amber, true, 'same validation loader');
  metricCard(s, 8.91, 1.65, 2.4, 1.65, 'Bicubic SSIM', '0.5568', C.coral, true, 'same validation loader');
  sectionLabel(s, 'Normalized comparison', 0.72, 4.08, 2.4, true);
  const bars = [['Bicubic', 22.9112, 0.5568, C.muted], ['RestormerSR', 27.8333, 0.7647, C.cyan]];
  bars.forEach((b, i) => { const y = 4.65 + i * 0.72; text(s, b[0], 0.72, y, 1.55, 0.2, { fontSize: 12, bold: true, color: C.white }); s.addShape(pptx.ShapeType.roundRect, { x: 2.45, y: y + 0.05, w: 5.0, h: 0.2, rectRadius: 0.04, fill: { color: '23385E' }, line: noLine }); s.addShape(pptx.ShapeType.roundRect, { x: 2.45, y: y + 0.05, w: 5.0 * b[1] / 30, h: 0.2, rectRadius: 0.04, fill: { color: b[3] }, line: noLine }); text(s, b[1].toFixed(4), 7.68, y - 0.01, 1.0, 0.2, { fontSize: 12, bold: true, color: b[3] }); s.addShape(pptx.ShapeType.roundRect, { x: 9.05, y: y + 0.05, w: 2.0, h: 0.2, rectRadius: 0.04, fill: { color: '23385E' }, line: noLine }); s.addShape(pptx.ShapeType.roundRect, { x: 9.05, y: y + 0.05, w: 2.0 * b[2], h: 0.2, rectRadius: 0.04, fill: { color: b[3] }, line: noLine }); text(s, b[2].toFixed(4), 11.2, y - 0.01, 0.72, 0.2, { fontSize: 12, bold: true, color: b[3], align: 'right' }); });
  text(s, 'PSNR', 6.7, 4.25, 0.7, 0.18, { fontSize: 9, color: '8EA1C2', bold: true }); text(s, 'SSIM', 10.2, 4.25, 0.7, 0.18, { fontSize: 9, color: '8EA1C2', bold: true });
  addNotes(s, ['Final comparison output recorded in the notebook: Bicubic 22.9112 PSNR / 0.5568 SSIM; Restormer 27.8333 PSNR / 0.7647 SSIM.']);
}

// 14. Run snapshots
{
  const s = pptx.addSlide(); addBg(s); addHeader(s, 13, 'Recorded Run Progression', 'Three Restormer result snapshots are present in the notebook output.'); addFooter(s);
  text(s, 'These are not three different architectures; they are successive recorded Restormer evaluation snapshots.', 0.72, 1.55, 8.6, 0.3, { fontSize: 14, color: C.slate });
  const runs = [['Snapshot 1', 27.0357, 0.7285, C.lilac], ['Snapshot 2', 27.6870, 0.7590, C.blue], ['Snapshot 3', 27.8333, 0.7647, C.cyan]];
  runs.forEach((r, i) => { const x = 0.72 + i * 2.75; card(s, x, 2.25, 2.28, 2.55, { fill: C.white, line: C.line }); text(s, r[0], x + 0.22, 2.52, 1.6, 0.2, { fontSize: 11, bold: true, color: C.slate }); text(s, r[1].toFixed(4), x + 0.22, 2.95, 1.7, 0.42, { fontSize: 25, bold: true, color: r[3] }); text(s, 'PSNR dB', x + 0.22, 3.42, 1.3, 0.16, { fontSize: 9, color: C.muted, bold: true }); text(s, r[2].toFixed(4), x + 0.22, 3.82, 1.5, 0.32, { fontSize: 20, bold: true, color: C.ink }); text(s, 'SSIM', x + 0.22, 4.2, 1.3, 0.16, { fontSize: 9, color: C.muted, bold: true }); });
  card(s, 8.9, 2.25, 2.98, 2.55, { fill: C.ink, line: C.ink });
  text(s, 'Epoch 35 log', 9.2, 2.58, 1.4, 0.2, { fontSize: 11, bold: true, color: C.cyan });
  text(s, '27.96 PSNR\n0.7698 SSIM', 9.2, 3.05, 2.2, 0.72, { fontSize: 24, bold: true, color: C.white });
  text(s, 'Training-time validation log; the final baseline cell reports 27.8333 / 0.7647.', 9.2, 4.1, 2.25, 0.4, { fontSize: 10, color: 'B8C6DE' });
  sectionLabel(s, 'Trend', 0.72, 5.45, 1.0);
  text(s, 'PSNR improvement across the recorded snapshots: +0.7976 dB from snapshot 1 to snapshot 3.', 1.65, 5.42, 8.5, 0.25, { fontSize: 14, bold: true, color: C.ink });
}

// 15. Team model table
{
  const s = pptx.addSlide(); addBg(s, true); addHeader(s, 14, 'Model Performance Comparison', 'A single view of the team reference models and my RestormerSR result.', true); addFooter(s, true);
  const cols = [0.72, 3.8, 6.2, 8.35, 10.25];
  ['Model', 'Role', 'PSNR', 'SSIM', 'Source'].forEach((v, i) => text(s, v.toUpperCase(), cols[i], 1.63, i === 0 ? 2.6 : 1.5, 0.2, { fontSize: 9, bold: true, color: C.cyan, charSpacing: 1.1 }));
  const data = [
    ['NAFNetSR', 'exploration baseline', '26.39 dB', '0.7552', 'team deck'],
    ['SCUNetSR', 'final team model', '27.28 dB', '0.7826', 'team deck'],
    ['RestormerSR', 'my contribution', '27.8333 dB', '0.7647', 'notebook']
  ];
  data.forEach((r, i) => { const y = 2.08 + i * 0.98; card(s, 0.72, y, 11.15, 0.72, { fill: i === 2 ? '15365E' : C.navy2, line: '28416F', shadow: false }); text(s, r[0], cols[0] + 0.2, y + 0.22, 2.55, 0.2, { fontSize: 14, bold: true, color: i === 2 ? C.cyan : C.white }); text(s, r[1], cols[1], y + 0.22, 1.95, 0.2, { fontSize: 11, color: 'B8C6DE' }); text(s, r[2], cols[2], y + 0.22, 1.45, 0.2, { fontSize: 14, bold: true, color: i === 2 ? C.cyan : C.white }); text(s, r[3], cols[3], y + 0.22, 1.15, 0.2, { fontSize: 14, bold: true, color: i === 1 ? C.coral : i === 2 ? C.cyan : C.white }); pill(s, r[4], cols[4], y + 0.18, 1.15, i === 2 ? C.cyan : '294873', i === 2 ? C.navy : C.white); });
  card(s, 0.72, 5.45, 11.15, 0.75, { fill: C.navy2, line: '28416F', shadow: false });
  text(s, 'Interpretation', 1.0, 5.69, 1.15, 0.2, { fontSize: 11, bold: true, color: C.cyan });
  text(s, 'RestormerSR leads the recorded PSNR values, while SCUNetSR leads SSIM. Use the same split and metric pipeline for a fair final ranking.', 2.4, 5.64, 8.8, 0.28, { fontSize: 12, color: C.white });
  addNotes(s, ['NAFNetSR and SCUNetSR values are transcribed from the supplied reference deck.', 'RestormerSR values are transcribed from the supplied notebook.']);
}

// 16. Configuration
{
  const s = pptx.addSlide(); addBg(s); addHeader(s, 15, 'Training Configuration', 'Competition preset used by the notebook for the final reported run.'); addFooter(s);
  const left = [['Model', 'RestormerSR'], ['Optimizer', 'AdamW'], ['Learning rate', '3e-4'], ['Epochs', '35'], ['Batch size', '4 at final stage']];
  const right = [['Patch curriculum', '32 -> 48 -> 64 -> 96 -> 128'], ['Pretrained init', 'gaussian_gray'], ['Precision', 'fp16'], ['EMA', 'enabled'], ['TTA', '8-way']];
  [left, right].forEach((list, col) => list.forEach((v, i) => { const x = 0.72 + col * 5.7; const y = 1.62 + i * 0.72; card(s, x, y, 5.1, 0.5, { fill: i % 2 ? C.paleBlue : C.white, line: i % 2 ? C.paleBlue : C.line, shadow: false }); text(s, v[0], x + 0.2, y + 0.14, 1.5, 0.18, { fontSize: 10, bold: true, color: C.slate }); text(s, v[1], x + 1.85, y + 0.14, 2.95, 0.18, { fontSize: 12, bold: true, color: C.ink }); }));
  card(s, 0.72, 5.55, 11.05, 0.62, { fill: C.ink, line: C.ink, shadow: false });
  text(s, 'Key implementation choice', 1.02, 5.75, 1.75, 0.18, { fontSize: 10.5, bold: true, color: C.cyan });
  text(s, 'The backbone stays DDP-safe during the warm-up freeze by using LR = 0 instead of toggling requires_grad.', 3.02, 5.7, 8.1, 0.24, { fontSize: 12, color: C.white });
}

// 17. Engineering notes
{
  const s = pptx.addSlide(); addBg(s, true); addHeader(s, 16, 'Engineering Notes & Limitations', 'The notebook includes safeguards for real training and submission failures.', true); addFooter(s, true);
  const notes = [
    ['Pretrained loading', 'Only rank 0 loads weights before Accelerate synchronization.'],
    ['Checkpoint choice', 'SWA top-k averaging is preferred for inference when available.'],
    ['Memory safety', 'Full-image inference is used for 128x128; tiled blending handles larger inputs.'],
    ['Metric coverage', 'This report does not claim LPIPS / DISTS values absent from the notebook.']
  ];
  notes.forEach((v, i) => { const x = 0.72 + (i % 2) * 5.72; const y = 1.72 + Math.floor(i / 2) * 1.65; card(s, x, y, 5.1, 1.22, { fill: C.navy2, line: '28416F', shadow: false }); dot(s, x + 0.24, y + 0.27, 0.24, [C.cyan, C.blue, C.coral, C.amber][i]); text(s, v[0], x + 0.66, y + 0.23, 3.7, 0.2, { fontSize: 13, bold: true, color: C.white }); text(s, v[1], x + 0.66, y + 0.6, 3.95, 0.32, { fontSize: 11, color: 'B8C6DE' }); });
  sectionLabel(s, 'Open comparison item', 0.72, 5.45, 2.3, true);
  text(s, 'Run all team models through one identical validation script before selecting the final submission model.', 0.72, 5.8, 9.5, 0.3, { fontSize: 18, bold: true, color: C.white });
}

// 18. Conclusion
{
  const s = pptx.addSlide(); addBg(s); addHeader(s, 17, 'Conclusion', 'What the RestormerSR contribution adds to the team solution.'); addFooter(s);
  const items = [
    ['01', 'Pretrained restoration', 'Official Restormer features transfer denoising knowledge into the KLA task.', C.blue],
    ['02', 'HR reconstruction', 'The 2x head learns high-resolution correction on top of bicubic identity.', C.cyan],
    ['03', 'Stable training', 'Progressive patches, EMA, SWA, and DDP-aware scheduling improve robustness.', C.coral],
    ['04', 'Strong PSNR', 'Recorded final notebook snapshot: 27.8333 dB PSNR / 0.7647 SSIM.', C.amber]
  ];
  items.forEach((v, i) => { const x = 0.72 + (i % 2) * 5.7; const y = 1.65 + Math.floor(i / 2) * 1.8; card(s, x, y, 5.05, 1.4, { fill: C.white, line: C.line }); dot(s, x + 0.24, y + 0.28, 0.38, v[3]); text(s, v[0], x + 0.24, y + 0.39, 0.38, 0.14, { fontSize: 9, bold: true, color: C.white, align: 'center' }); text(s, v[1], x + 0.84, y + 0.27, 3.75, 0.23, { fontSize: 15, bold: true }); text(s, v[2], x + 0.84, y + 0.7, 3.8, 0.36, { fontSize: 11, color: C.slate }); });
  card(s, 0.72, 5.65, 11.05, 0.58, { fill: C.ink, line: C.ink, shadow: false });
  text(s, 'Best final decision: compare RestormerSR and SCUNetSR under one aligned metric protocol.', 1.05, 5.84, 9.9, 0.2, { fontSize: 13, bold: true, color: C.white });
}

// 19. Resources
{
  const s = pptx.addSlide(); addBg(s, true);
  text(s, 'THANK YOU', 0.72, 0.8, 2.4, 0.22, { fontSize: 11, bold: true, color: C.cyan, charSpacing: 1.8 });
  text(s, 'Questions?', 0.72, 1.45, 5.2, 0.62, { fontSize: 42, bold: true, color: C.white });
  text(s, 'RestormerSR contribution report', 0.72, 2.25, 5.0, 0.3, { fontSize: 17, color: 'B8C6DE' });
  card(s, 0.72, 3.2, 5.65, 1.5, { fill: C.navy2, line: '28416F', shadow: false });
  text(s, 'Resources', 1.02, 3.5, 1.2, 0.2, { fontSize: 12, bold: true, color: C.cyan });
  text(s, 'swz30/Restormer  |  CVPR 2022\nNotebook: kla-model (15).ipynb\nReference: output.pptx', 1.02, 3.9, 4.55, 0.58, { fontSize: 13, color: C.white });
  for (let i = 0; i < 28; i++) { const x = 8.0 + (i % 7) * 0.42; const y = 1.15 + Math.floor(i / 7) * 0.42; const fill = [C.cyan, C.blue, C.lilac, C.coral][i % 4]; s.addShape(pptx.ShapeType.roundRect, { x, y, w: 0.28, h: 0.28, rectRadius: 0.03, fill: { color: fill, transparency: 35 + (i % 4) * 12 }, line: noLine }); }
  s.addShape(pptx.ShapeType.arc, { x: 7.15, y: 0.35, w: 4.5, h: 4.5, line: { color: C.cyan, transparency: 68, width: 1.2 }, rotate: 25 });
  text(s, 'Asvinth', 0.72, 6.55, 2.0, 0.22, { fontSize: 12, bold: true, color: C.white });
  text(s, 'KLA Hackathon 2026', 0.72, 6.86, 2.8, 0.18, { fontSize: 9.5, color: '8EA1C2' });
  addFooter(s, true, 'RESTORMERSR CONTRIBUTION');
}

pptx.writeFile({ fileName: 'asvinth_restormer_report.pptx' });
