/**
 * PPTX renderer for the slide model. Every layout is drawn with native text
 * boxes and shapes, so the exported deck stays editable in PowerPoint, Keynote
 * and WPS instead of becoming one image per slide.
 */
import PptxGenJS from 'pptxgenjs'

const FONT = 'Microsoft YaHei'
const INK = '000000'

/** Slide geometry matching the 1280x720 HTML preview (96 px per inch). */
const DPI = 96
const WIDTH = 1280
const HEIGHT = 720

/** Convert preview pixels to inches. */
function inch(px) {
  return +(px / DPI).toFixed(3)
}

/** Convert preview pixels to points. */
function pt(px) {
  return +(px * 0.75).toFixed(2)
}

/** Theme palettes — keep in sync with client.js. */
export const THEMES = {
  forest: {
    ink: '0B3B32', deep: '114F42', accent: '2C8F78', soft: 'DCEBE4', cream: 'F8F3E7',
    paper: 'FFFEF9', muted: '66756E', gold: 'C39B53', line: 'D9D3C4', onDark: 'FFF9EC',
  },
  navy: {
    ink: '102A43', deep: '163B59', accent: '2E7197', soft: 'DDE8EF', cream: 'F4F0E6',
    paper: 'FFFEFB', muted: '62748A', gold: 'C4A15A', line: 'D5DCE4', onDark: 'FBF8F0',
  },
  sand: {
    ink: '3A261A', deep: '583A28', accent: 'A45D3D', soft: 'F0E1D2', cream: 'F7EFE2',
    paper: 'FFFDF8', muted: '806E62', gold: 'C4954B', line: 'E4D7C7', onDark: 'FFFAF0',
  },
  ink: {
    ink: '131416', deep: '25272B', accent: '56606C', soft: 'E6E5E0', cream: 'F2EEE4',
    paper: 'FFFEFC', muted: '6B6D71', gold: 'B58B3C', line: 'D9D5CC', onDark: 'FBF7EE',
  },
}

function themeOf(deck) {
  return THEMES[deck.theme] ?? THEMES.forest
}

/** The deck title shown in the small footer. */
function footerText(deck) {
  return String(deck.title ?? '').replace(/\s+/g, ' ').slice(0, 90)
}

/** Add a subtle page number and footer. */
function chromeFooter(slide, pptx, deck, index, dark = false) {
  const t = themeOf(deck)
  const color = dark ? t.onDark : t.muted
  slide.addText(footerText(deck), {
    x: inch(64), y: inch(682), w: inch(860), h: inch(22), fontFace: FONT, fontSize: 8,
    color, margin: 0, valign: 'middle', fit: 'shrink',
  })
  slide.addText(String(index + 1).padStart(2, '0'), {
    x: inch(1140), y: inch(676), w: inch(76), h: inch(28), fontFace: FONT, fontSize: 13,
    bold: true, color: dark ? t.gold : t.accent, align: 'right', margin: 0, valign: 'middle',
  })
}

/** Add a horizontal rule. */
function rule(slide, pptx, x, y, w, color, width = 0.75, transparency) {
  slide.addShape(pptx.ShapeType.line, {
    x: inch(x), y: inch(y), w: inch(w), h: 0,
    line: { color, width, transparency },
  })
}

/** Add a rounded card. */
function card(slide, pptx, x, y, w, h, fill, line, radius = 0.08) {
  slide.addShape(pptx.ShapeType.roundRect, {
    x: inch(x), y: inch(y), w: inch(w), h: inch(h), rectRadius: radius,
    fill: { color: fill },
    line: line === undefined ? { color: fill, transparency: 100 } : { color: line, width: 0.75 },
  })
}

/** Add a small heading block used by the content layouts. */
function header(pptx, slide, deck, slideData, dark = false) {
  const t = themeOf(deck)
  slide.background = { color: dark ? t.ink : t.paper }
  slide.addShape(pptx.ShapeType.rect, {
    x: inch(64), y: inch(48), w: inch(28), h: inch(4),
    fill: { color: dark ? t.gold : t.accent }, line: { color: dark ? t.gold : t.accent, transparency: 100 },
  })
  if (slideData.eyebrow) {
    slide.addText(slideData.eyebrow.toUpperCase(), {
      x: inch(104), y: inch(37), w: inch(980), h: inch(28), fontFace: FONT, fontSize: 9.5,
      bold: true, color: dark ? t.gold : t.accent, charSpacing: 1.6, margin: 0, valign: 'middle', fit: 'shrink',
    })
  }
  slide.addText(slideData.title ?? '', {
    x: inch(64), y: inch(68), w: inch(1080), h: inch(62), fontFace: FONT, fontSize: 26,
    bold: true, color: dark ? t.onDark : t.ink, margin: 0, valign: 'middle', fit: 'shrink',
  })
  if (slideData.subtitle) {
    slide.addText(slideData.subtitle, {
      x: inch(64), y: inch(129), w: inch(1050), h: inch(30), fontFace: FONT, fontSize: 11.5,
      color: dark ? t.soft : t.muted, margin: 0, valign: 'middle', fit: 'shrink',
    })
  }
  rule(slide, pptx, 64, 164, 1152, dark ? t.deep : t.line, 0.8)
}

function eyebrowLine(pptx, slide, deck, slideData, x = 64, y = 54, dark = true) {
  const t = themeOf(deck)
  slide.addText((slideData.eyebrow ?? '').toUpperCase(), {
    x: inch(x), y: inch(y), w: inch(800), h: inch(24), fontFace: FONT, fontSize: 9.5, bold: true,
    color: dark ? t.gold : t.accent, charSpacing: 1.6, margin: 0, valign: 'middle', fit: 'shrink',
  })
}

/** Decorative rings for dark slides. */
function rings(pptx, slide, deck) {
  const t = themeOf(deck)
  slide.addShape(pptx.ShapeType.ellipse, {
    x: inch(890), y: inch(-200), w: inch(560), h: inch(560),
    fill: { color: t.accent, transparency: 86 }, line: { color: t.gold, transparency: 82, width: 1 },
  })
  slide.addShape(pptx.ShapeType.ellipse, {
    x: inch(1000), y: inch(60), w: inch(310), h: inch(310),
    fill: { color: t.accent, transparency: 100 }, line: { color: t.gold, transparency: 75, width: 1 },
  })
  slide.addShape(pptx.ShapeType.ellipse, {
    x: inch(1120), y: inch(160), w: inch(70), h: inch(70),
    fill: { color: t.gold, transparency: 30 }, line: { color: t.gold, transparency: 100 },
  })
}

function drawCover(pptx, slide, deck, data, index) {
  const t = themeOf(deck)
  slide.background = { color: t.ink }
  rings(pptx, slide, deck)
  slide.addShape(pptx.ShapeType.rect, {
    x: inch(64), y: inch(174), w: inch(6), h: inch(248),
    fill: { color: t.gold }, line: { color: t.gold, transparency: 100 },
  })
  eyebrowLine(pptx, slide, deck, data, 96, 160)
  slide.addText(data.title ?? '', {
    x: inch(96), y: inch(200), w: inch(870), h: inch(214), fontFace: FONT, fontSize: 44,
    bold: true, color: t.onDark, margin: 0, valign: 'top', fit: 'shrink', lineSpacingMultiple: 1.08,
  })
  if (data.subtitle) {
    slide.addText(data.subtitle, {
      x: inch(96), y: inch(432), w: inch(760), h: inch(96), fontFace: FONT, fontSize: 17,
      color: t.soft, margin: 0, valign: 'top', fit: 'shrink', lineSpacingMultiple: 1.25,
    })
  }
  if (data.meta) {
    slide.addText(data.meta, {
      x: inch(96), y: inch(600), w: inch(700), h: inch(34), fontFace: FONT, fontSize: 11,
      color: t.gold, margin: 0, valign: 'middle', fit: 'shrink',
    })
  }
  chromeFooter(slide, pptx, deck, index, true)
}

function drawSection(pptx, slide, deck, data, index) {
  const t = themeOf(deck)
  slide.background = { color: t.ink }
  rings(pptx, slide, deck)
  eyebrowLine(pptx, slide, deck, data, 64, 70)
  slide.addText(String(index + 1).padStart(2, '0'), {
    x: inch(64), y: inch(190), w: inch(300), h: inch(180), fontFace: FONT, fontSize: 96,
    bold: true, color: t.gold, margin: 0, valign: 'middle', fit: 'shrink',
  })
  slide.addShape(pptx.ShapeType.rect, {
    x: inch(404), y: inch(232), w: inch(4), h: inch(148),
    fill: { color: t.accent }, line: { color: t.accent, transparency: 100 },
  })
  slide.addText(data.title ?? '', {
    x: inch(444), y: inch(196), w: inch(720), h: inch(150), fontFace: FONT, fontSize: 32,
    bold: true, color: t.onDark, margin: 0, valign: 'middle', fit: 'shrink', lineSpacingMultiple: 1.12,
  })
  if (data.subtitle) {
    slide.addText(data.subtitle, {
      x: inch(446), y: inch(354), w: inch(680), h: inch(74), fontFace: FONT, fontSize: 14,
      color: t.soft, margin: 0, valign: 'top', fit: 'shrink', lineSpacingMultiple: 1.2,
    })
  }
  chromeFooter(slide, pptx, deck, index, true)
}

function drawBullets(pptx, slide, deck, data, index) {
  const t = themeOf(deck)
  slide.background = { color: t.paper }
  eyebrowLine(pptx, slide, deck, data, 64, 54, false)
  slide.addText(data.title ?? '', {
    x: inch(64), y: inch(96), w: inch(330), h: inch(200), fontFace: FONT, fontSize: 31,
    bold: true, color: t.ink, margin: 0, valign: 'top', fit: 'shrink', lineSpacingMultiple: 1.08,
  })
  slide.addShape(pptx.ShapeType.rect, {
    x: inch(64), y: inch(310), w: inch(52), h: inch(4),
    fill: { color: t.gold }, line: { color: t.gold, transparency: 100 },
  })
  if (data.subtitle) {
    slide.addText(data.subtitle, {
      x: inch(64), y: inch(338), w: inch(310), h: inch(170), fontFace: FONT, fontSize: 12.5,
      color: t.muted, margin: 0, valign: 'top', fit: 'shrink', lineSpacingMultiple: 1.3,
    })
  }
  slide.addShape(pptx.ShapeType.line, {
    x: inch(430), y: inch(104), w: 0, h: inch(540),
    line: { color: t.line, width: 0.8 },
  })
  const bullets = data.bullets ?? []
  const n = Math.max(1, bullets.length)
  const top = 112
  const available = 520
  const row = available / n
  const size = n <= 3 ? 17 : n <= 4 ? 15.5 : n <= 5 ? 14 : 12.5
  bullets.forEach((bullet, i) => {
    const y = top + i * row
    slide.addText(String(i + 1).padStart(2, '0'), {
      x: inch(472), y: inch(y + 4), w: inch(52), h: inch(34), fontFace: FONT, fontSize: 10.5,
      bold: true, color: t.accent, margin: 0, valign: 'top',
    })
    slide.addText(bullet, {
      x: inch(530), y: inch(y), w: inch(680), h: inch(Math.max(44, row - 16)), fontFace: FONT,
      fontSize: size, color: t.ink, margin: 0, valign: 'top', fit: 'shrink', lineSpacingMultiple: 1.25,
    })
    if (i < n - 1) {
      slide.addShape(pptx.ShapeType.line, {
        x: inch(472), y: inch(y + row - 10), w: inch(732), h: 0,
        line: { color: t.line, width: 0.6, transparency: 35 },
      })
    }
  })
  chromeFooter(slide, pptx, deck, index, false)
}

function drawCards(pptx, slide, deck, data, index) {
  const t = themeOf(deck)
  header(pptx, slide, deck, data, false)
  const cards = data.cards ?? []
  const n = Math.min(4, Math.max(1, cards.length))
  const gap = 22
  const width = (1152 - gap * (n - 1)) / n
  const y = 192
  const h = 432
  for (let i = 0; i < n; i += 1) {
    const c = cards[i] ?? { title: '', body: '', tag: '' }
    const x = 64 + i * (width + gap)
    card(slide, pptx, x, y, width, h, t.soft, t.line)
    slide.addShape(pptx.ShapeType.rect, {
      x: inch(x + 22), y: inch(y + 22), w: inch(36), h: inch(3),
      fill: { color: i === 0 ? t.gold : t.accent }, line: { color: t.accent, transparency: 100 },
    })
    if (c.tag) {
      slide.addText(c.tag, {
        x: inch(x + 22), y: inch(y + 36), w: inch(width - 44), h: inch(26), fontFace: FONT,
        fontSize: 9.5, bold: true, color: t.accent, charSpacing: 1.4, margin: 0, valign: 'middle', fit: 'shrink',
      })
    }
    slide.addText(c.title ?? '', {
      x: inch(x + 22), y: inch(y + 76), w: inch(width - 44), h: inch(70), fontFace: FONT,
      fontSize: n <= 2 ? 19 : 16, bold: true, color: t.ink, margin: 0, valign: 'top', fit: 'shrink',
      lineSpacingMultiple: 1.1,
    })
    slide.addText(c.body ?? '', {
      x: inch(x + 22), y: inch(y + 160), w: inch(width - 44), h: inch(h - 190), fontFace: FONT,
      fontSize: n <= 2 ? 13 : 11.5, color: t.muted, margin: 0, valign: 'top', fit: 'shrink',
      lineSpacingMultiple: 1.3,
    })
    slide.addText(String(i + 1).padStart(2, '0'), {
      x: inch(x + width - 70), y: inch(y + 18), w: inch(48), h: inch(36), fontFace: FONT,
      fontSize: 12, bold: true, color: t.line, align: 'right', margin: 0, valign: 'middle',
    })
  }
  chromeFooter(slide, pptx, deck, index, false)
}

function drawTimeline(pptx, slide, deck, data, index) {
  const t = themeOf(deck)
  header(pptx, slide, deck, data, false)
  const steps = data.steps ?? []
  const n = Math.min(5, Math.max(1, steps.length))
  const left = 96
  const right = 1184
  const col = (right - left) / n
  const cy = 300
  const startX = left + col / 2
  const endX = left + col * (n - 1) + col / 2
  slide.addShape(pptx.ShapeType.line, {
    x: inch(startX), y: inch(cy), w: inch(endX - startX), h: 0,
    line: { color: t.line, width: 1.2 },
  })
  for (let i = 0; i < n; i += 1) {
    const s = steps[i] ?? { title: '', body: '', tag: '' }
    const cx = left + col * i + col / 2
    slide.addShape(pptx.ShapeType.ellipse, {
      x: inch(cx - 29), y: inch(cy - 29), w: inch(58), h: inch(58),
      fill: { color: i === 0 ? t.accent : t.deep }, line: { color: i === 0 ? t.accent : t.gold, width: 1.2 },
    })
    slide.addText(s.tag || String(i + 1).padStart(2, '0'), {
      x: inch(cx - 29), y: inch(cy - 29), w: inch(58), h: inch(58), fontFace: FONT, fontSize: 10,
      bold: true, color: t.onDark, align: 'center', valign: 'middle', margin: 0,
    })
    const tw = col - 20
    slide.addText(s.title ?? '', {
      x: inch(cx - tw / 2), y: inch(cy + 52), w: inch(tw), h: inch(52), fontFace: FONT, fontSize: 15,
      bold: true, color: t.ink, align: 'center', margin: 0, valign: 'top', fit: 'shrink',
    })
    slide.addText(s.body ?? '', {
      x: inch(cx - tw / 2), y: inch(cy + 108), w: inch(tw), h: inch(160), fontFace: FONT, fontSize: 11,
      color: t.muted, align: 'center', margin: 0, valign: 'top', fit: 'shrink', lineSpacingMultiple: 1.25,
    })
  }
  chromeFooter(slide, pptx, deck, index, false)
}

function drawMetrics(pptx, slide, deck, data, index) {
  const t = themeOf(deck)
  header(pptx, slide, deck, data, true)
  const stats = data.stats ?? []
  const n = Math.min(4, Math.max(1, stats.length))
  const gap = 22
  const width = (1152 - gap * (n - 1)) / n
  const y = 204
  const h = 408
  for (let i = 0; i < n; i += 1) {
    const s = stats[i] ?? { value: '', label: '', note: '' }
    const x = 64 + i * (width + gap)
    card(slide, pptx, x, y, width, h, t.deep, t.accent, 0.07)
    slide.addText(s.value ?? '', {
      x: inch(x + 22), y: inch(y + 46), w: inch(width - 44), h: inch(112), fontFace: FONT,
      fontSize: n <= 3 ? 43 : 34, bold: true, color: t.gold, margin: 0, valign: 'middle', fit: 'shrink',
    })
    slide.addText(s.label ?? '', {
      x: inch(x + 22), y: inch(y + 178), w: inch(width - 44), h: inch(60), fontFace: FONT,
      fontSize: 14, bold: true, color: t.onDark, margin: 0, valign: 'top', fit: 'shrink',
    })
    slide.addText(s.note ?? '', {
      x: inch(x + 22), y: inch(y + 248), w: inch(width - 44), h: inch(110), fontFace: FONT,
      fontSize: 10.5, color: t.soft, margin: 0, valign: 'top', fit: 'shrink', lineSpacingMultiple: 1.3,
    })
  }
  chromeFooter(slide, pptx, deck, index, true)
}

function drawTwoColumn(pptx, slide, deck, data, index) {
  const t = themeOf(deck)
  header(pptx, slide, deck, data, false)
  const blocks = [
    { block: data.left ?? {}, x: 64, fill: t.soft, line: undefined, tag: 'A' },
    { block: data.right ?? {}, x: 656, fill: t.cream, line: t.line, tag: 'B' },
  ]
  for (const { block, x, fill, line, tag } of blocks) {
    card(slide, pptx, x, 192, 560, 432, fill, line)
    slide.addText(tag, {
      x: inch(x + 28), y: inch(214), w: inch(40), h: inch(30), fontFace: FONT, fontSize: 11,
      bold: true, color: t.accent, margin: 0, valign: 'middle',
    })
    slide.addText(block.title ?? '', {
      x: inch(x + 28), y: inch(248), w: inch(500), h: inch(58), fontFace: FONT, fontSize: 18,
      bold: true, color: t.ink, margin: 0, valign: 'middle', fit: 'shrink',
    })
    const bullets = block.bullets ?? []
    const n = Math.max(1, bullets.length)
    const startY = 322
    const row = Math.min(64, 270 / n)
    const size = n <= 4 ? 13 : 11.5
    bullets.forEach((bullet, i) => {
      const y = startY + i * row
      slide.addText('•', {
        x: inch(x + 28), y: inch(y), w: inch(18), h: inch(28), fontFace: FONT, fontSize: 15,
        bold: true, color: t.accent, margin: 0, valign: 'top',
      })
      slide.addText(bullet, {
        x: inch(x + 52), y: inch(y), w: inch(476), h: inch(Math.max(28, row - 10)), fontFace: FONT,
        fontSize: size, color: t.ink, margin: 0, valign: 'top', fit: 'shrink', lineSpacingMultiple: 1.2,
      })
    })
  }
  chromeFooter(slide, pptx, deck, index, false)
}

function drawQuote(pptx, slide, deck, data, index) {
  const t = themeOf(deck)
  slide.background = { color: t.ink }
  rings(pptx, slide, deck)
  eyebrowLine(pptx, slide, deck, data, 64, 64)
  slide.addText('“', {
    x: inch(86), y: inch(120), w: inch(230), h: inch(220), fontFace: FONT, fontSize: 118,
    bold: true, color: t.gold, margin: 0, valign: 'top',
  })
  slide.addText(data.quote ?? '', {
    x: inch(168), y: inch(196), w: inch(960), h: inch(280), fontFace: FONT, fontSize: 31,
    color: t.onDark, margin: 0, valign: 'top', fit: 'shrink', lineSpacingMultiple: 1.22,
  })
  slide.addShape(pptx.ShapeType.rect, {
    x: inch(168), y: inch(500), w: inch(80), h: inch(3),
    fill: { color: t.accent }, line: { color: t.accent, transparency: 100 },
  })
  if (data.attribution) {
    slide.addText(data.attribution, {
      x: inch(168), y: inch(520), w: inch(760), h: inch(50), fontFace: FONT, fontSize: 12.5,
      color: t.soft, margin: 0, valign: 'middle', fit: 'shrink',
    })
  }
  chromeFooter(slide, pptx, deck, index, true)
}

function drawClosing(pptx, slide, deck, data, index) {
  const t = themeOf(deck)
  slide.background = { color: t.ink }
  rings(pptx, slide, deck)
  if (data.eyebrow) {
    slide.addText(data.eyebrow.toUpperCase(), {
      x: inch(240), y: inch(190), w: inch(800), h: inch(28), fontFace: FONT, fontSize: 10,
      bold: true, color: t.gold, charSpacing: 2, align: 'center', margin: 0, valign: 'middle',
    })
  }
  slide.addText(data.title ?? '谢谢', {
    x: inch(180), y: inch(238), w: inch(920), h: inch(176), fontFace: FONT, fontSize: 58,
    bold: true, color: t.onDark, align: 'center', margin: 0, valign: 'middle', fit: 'shrink',
  })
  slide.addShape(pptx.ShapeType.rect, {
    x: inch(604), y: inch(430), w: inch(72), h: inch(4),
    fill: { color: t.gold }, line: { color: t.gold, transparency: 100 },
  })
  if (data.subtitle) {
    slide.addText(data.subtitle, {
      x: inch(250), y: inch(456), w: inch(780), h: inch(72), fontFace: FONT, fontSize: 16,
      color: t.soft, align: 'center', margin: 0, valign: 'top', fit: 'shrink', lineSpacingMultiple: 1.2,
    })
  }
  chromeFooter(slide, pptx, deck, index, true)
}

/** Build one PPTX file from a normalised deck. */
export async function buildPptx(deck) {
  const pptx = new PptxGenJS()
  pptx.layout = 'LAYOUT_WIDE'
  pptx.author = 'DeepSeek Harness · Slide workspace'
  pptx.company = 'DeepSeek Harness'
  pptx.subject = 'Presentation generated through a conversational slide workspace'
  pptx.title = deck.title
  pptx.lang = 'zh-CN'
  pptx.theme = { headFontFace: FONT, bodyFontFace: FONT }

  deck.slides.forEach((data, index) => {
    const slide = pptx.addSlide()
    switch (data.layout) {
      case 'cover': drawCover(pptx, slide, deck, data, index); break
      case 'section': drawSection(pptx, slide, deck, data, index); break
      case 'cards': drawCards(pptx, slide, deck, data, index); break
      case 'timeline': drawTimeline(pptx, slide, deck, data, index); break
      case 'metrics': drawMetrics(pptx, slide, deck, data, index); break
      case 'two-column': drawTwoColumn(pptx, slide, deck, data, index); break
      case 'quote': drawQuote(pptx, slide, deck, data, index); break
      case 'closing': drawClosing(pptx, slide, deck, data, index); break
      case 'bullets':
      default:
        drawBullets(pptx, slide, deck, data, index)
        break
    }
    if (data.notes) slide.addNotes(data.notes)
  })

  const output = await pptx.write({ outputType: 'nodebuffer', compression: true })
  return Buffer.isBuffer(output)
    ? output
    : output instanceof Uint8Array
      ? Buffer.from(output)
      : Buffer.from(output)
}
