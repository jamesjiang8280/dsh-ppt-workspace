/**
 * Slide-deck data model shared by the Host tool, the HTTP API and the PPTX
 * builder. The browser renders the same structure; keep the two in sync.
 *
 * Layouts are deliberately structured rather than free-form shapes: the agent
 * describes intent, the workspace owns the look, and the PPTX keeps editable
 * text and shapes instead of flattened screenshots.
 */

export const LAYOUTS = [
  'cover',
  'section',
  'bullets',
  'cards',
  'timeline',
  'metrics',
  'two-column',
  'quote',
  'closing',
]

export const LAYOUT_LABELS = {
  cover: '封面',
  section: '章节',
  bullets: '要点',
  cards: '卡片',
  timeline: '时间线',
  metrics: '数据',
  'two-column': '对比',
  quote: '引言',
  closing: '结束页',
}

export const THEME_IDS = ['forest', 'navy', 'sand', 'ink']
export const DEFAULT_THEME = 'forest'
export const MAX_SLIDES = 80
export const MAX_BULLETS = 8
export const MAX_CARDS = 4
export const MAX_STEPS = 5
export const MAX_STATS = 4
export const MAX_TEXT = 4000

const LAYOUT_SET = new Set(LAYOUTS)
const THEME_SET = new Set(THEME_IDS)

/** A compact, collision-resistant id for a slide. */
export function slideId() {
  return `s-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`
}

/** Convert an untrusted value to a trimmed bounded string. */
function text(value, max = MAX_TEXT) {
  if (typeof value === 'number' && Number.isFinite(value)) value = String(value)
  if (typeof value !== 'string') return ''
  return value.replace(/\r\n?/g, '\n').trim().slice(0, max)
}

/** Convert to a list of strings, dropping empty entries. */
function stringList(value, max) {
  if (!Array.isArray(value)) return []
  const list = []
  for (const raw of value) {
    const item = typeof raw === 'string'
      ? raw
      : raw && typeof raw === 'object'
        ? (raw.text ?? raw.label ?? raw.title ?? '')
        : ''
    const valueText = text(item)
    if (valueText !== '') list.push(valueText)
    if (list.length >= max) break
  }
  return list
}

function cardList(value, max = MAX_CARDS) {
  if (!Array.isArray(value)) return []
  const list = []
  for (const raw of value) {
    if (raw === null || typeof raw !== 'object') continue
    list.push({
      title: text(raw.title ?? raw.heading ?? raw.name),
      body: text(raw.body ?? raw.text ?? raw.description),
      tag: text(raw.tag ?? raw.label ?? raw.kicker, 80),
    })
    if (list.length >= max) break
  }
  return list
}

function statList(value, max = MAX_STATS) {
  if (!Array.isArray(value)) return []
  const list = []
  for (const raw of value) {
    if (raw === null || typeof raw !== 'object') continue
    list.push({
      value: text(raw.value ?? raw.number ?? raw.stat ?? '', 80),
      label: text(raw.label ?? raw.title ?? '', 160),
      note: text(raw.note ?? raw.body ?? '', 300),
    })
    if (list.length >= max) break
  }
  return list
}

function columnBlock(value) {
  const block = value !== null && typeof value === 'object' ? value : {}
  return {
    title: text(block.title ?? block.heading ?? ''),
    bullets: stringList(block.bullets ?? block.items ?? block.points, MAX_BULLETS),
  }
}

/** A sensible slide of each layout, used by the `add_slide` operation. */
export function defaultSlide(layout) {
  switch (layout) {
    case 'cover':
      return {
        layout: 'cover',
        eyebrow: 'PRESENTATION',
        title: '未命名演示文稿',
        subtitle: '在左侧对话中告诉 AI 你想讲什么',
        meta: '',
      }
    case 'section':
      return {
        layout: 'section',
        eyebrow: 'SECTION',
        title: '章节标题',
        subtitle: '这一部分的重点',
      }
    case 'bullets':
      return {
        layout: 'bullets',
        eyebrow: 'KEY POINTS',
        title: '核心要点',
        subtitle: '',
        bullets: ['要点一', '要点二', '要点三'],
      }
    case 'cards':
      return {
        layout: 'cards',
        eyebrow: 'MODULES',
        title: '关键模块',
        subtitle: '',
        cards: [
          { title: '模块一', body: '用一句话说明它解决什么问题。', tag: '01' },
          { title: '模块二', body: '用一句话说明它解决什么问题。', tag: '02' },
          { title: '模块三', body: '用一句话说明它解决什么问题。', tag: '03' },
        ],
      }
    case 'timeline':
      return {
        layout: 'timeline',
        eyebrow: 'ROADMAP',
        title: '实施路径',
        subtitle: '',
        steps: [
          { title: '第一阶段', body: '明确目标与范围', tag: '01' },
          { title: '第二阶段', body: '推进关键任务', tag: '02' },
          { title: '第三阶段', body: '复盘并持续优化', tag: '03' },
        ],
      }
    case 'metrics':
      return {
        layout: 'metrics',
        eyebrow: 'BY THE NUMBERS',
        title: '关键数据',
        subtitle: '',
        stats: [
          { value: '92%', label: '核心指标', note: '说明数据口径与时间范围' },
          { value: '3.2x', label: '增长倍数', note: '说明对比基线' },
          { value: '18', label: '覆盖场景', note: '说明场景范围' },
        ],
      }
    case 'two-column':
      return {
        layout: 'two-column',
        eyebrow: 'COMPARISON',
        title: '方案对比',
        subtitle: '',
        left: { title: '方案 A', bullets: ['优势一', '优势二', '优势三'] },
        right: { title: '方案 B', bullets: ['优势一', '优势二', '优势三'] },
      }
    case 'quote':
      return {
        layout: 'quote',
        eyebrow: 'QUOTE',
        quote: '在这里写下一句有力量的话。',
        attribution: '',
      }
    case 'closing':
      return {
        layout: 'closing',
        title: '谢谢',
        subtitle: '欢迎交流与讨论',
        eyebrow: 'THANK YOU',
      }
    default:
      return defaultSlide('bullets')
  }
}

/** Normalise one slide, preserving a stable id. */
export function normalizeSlide(raw, index = 0) {
  const input = raw !== null && typeof raw === 'object' ? raw : {}
  let layout = typeof input.layout === 'string' ? input.layout.trim() : ''
  if (!LAYOUT_SET.has(layout)) layout = 'bullets'
  const base = defaultSlide(layout)
  const slide = {
    id: typeof input.id === 'string' && /^[A-Za-z0-9_.-]{1,80}$/.test(input.id)
      ? input.id
      : slideId(),
    layout,
    eyebrow: text(input.eyebrow ?? base.eyebrow, 160),
    title: text(input.title ?? base.title, 300),
    subtitle: text(input.subtitle ?? base.subtitle, 600),
    notes: text(input.notes, MAX_TEXT),
  }
  if (layout === 'cover') {
    slide.meta = text(input.meta ?? base.meta, 300)
  }
  if (layout === 'bullets') {
    slide.bullets = stringList(input.bullets, MAX_BULLETS)
    if (slide.bullets.length === 0) slide.bullets = base.bullets
  }
  if (layout === 'cards') {
    slide.cards = cardList(input.cards)
    if (slide.cards.length === 0) slide.cards = base.cards
  }
  if (layout === 'timeline') {
    slide.steps = cardList(input.steps, MAX_STEPS)
    if (slide.steps.length === 0) slide.steps = base.steps
  }
  if (layout === 'metrics') {
    slide.stats = statList(input.stats)
    if (slide.stats.length === 0) slide.stats = base.stats
  }
  if (layout === 'two-column') {
    slide.left = columnBlock(input.left ?? base.left)
    slide.right = columnBlock(input.right ?? base.right)
  }
  if (layout === 'quote') {
    slide.quote = text(input.quote ?? base.quote, 800)
    slide.attribution = text(input.attribution ?? base.attribution, 200)
  }
  return slide
}

/** The blank deck used when the workspace is opened for the first time. */
export function blankDeck(title = '未命名演示文稿') {
  return normalizeDeck({
    title,
    theme: DEFAULT_THEME,
    slides: [defaultSlide('cover')],
  })
}

/** Normalise a full stored deck. */
export function normalizeDeck(raw) {
  const input = raw !== null && typeof raw === 'object' ? raw : {}
  let slides = Array.isArray(input.slides) ? input.slides.slice(0, MAX_SLIDES).map((s, i) => normalizeSlide(s, i)) : []
  if (slides.length === 0) slides = [normalizeSlide(defaultSlide('cover'))]
  const theme = THEME_SET.has(input.theme) ? input.theme : DEFAULT_THEME
  const title = text(input.title, 200) || '未命名演示文稿'
  return {
    id: typeof input.id === 'string' && input.id !== '' ? input.id : `deck-${Date.now().toString(36)}`,
    title,
    theme,
    slides,
    version: Number.isInteger(input.version) && input.version > 0 ? input.version : 1,
    createdAt: typeof input.createdAt === 'string' ? input.createdAt : new Date().toISOString(),
    updatedAt: typeof input.updatedAt === 'string' ? input.updatedAt : new Date().toISOString(),
    exportPath: typeof input.exportPath === 'string' ? input.exportPath : '',
    exportedVersion: Number.isInteger(input.exportedVersion) ? input.exportedVersion : 0,
  }
}

/** Build a deck from tool arguments, assigning new slide ids. */
export function buildDeck(args = {}) {
  const requested = Array.isArray(args.slides) ? args.slides : []
  const slides = requested.length > 0
    ? requested.slice(0, MAX_SLIDES).map((slide) => normalizeSlide(slide))
    : [normalizeSlide(defaultSlide('cover'))]
  const title = text(args.title, 200) || text(slides[0]?.title, 200) || '未命名演示文稿'
  return normalizeDeck({
    title,
    theme: THEME_SET.has(args.theme) ? args.theme : DEFAULT_THEME,
    slides,
    version: 1,
    exportedVersion: 0,
  })
}

/** Positional lookup: the model and URL use 1-based slide numbers. */
export function slideAt(deck, position) {
  const index = Number(position)
  if (!Number.isInteger(index) || index < 1 || index > deck.slides.length) {
    throw Object.assign(new Error(`slide ${position} is outside 1..${deck.slides.length}`), { code: 'slide-out-of-range' })
  }
  return index - 1
}

const UNSAFE_PATH = new Set(['__proto__', 'prototype', 'constructor'])

/** Apply one `set_field` path to a slide, after validating every segment. */
export function setFieldPath(slide, path, value) {
  if (!Array.isArray(path) || path.length === 0) {
    throw Object.assign(new Error('path must be a non-empty array'), { code: 'invalid-path' })
  }
  let target = slide
  for (let i = 0; i < path.length - 1; i += 1) {
    const key = path[i]
    if (UNSAFE_PATH.has(String(key))) {
      throw Object.assign(new Error('forbidden path segment'), { code: 'invalid-path' })
    }
    const next = target?.[key]
    if (next === null || typeof next !== 'object') {
      throw Object.assign(new Error(`path segment ${String(key)} does not exist`), { code: 'invalid-path' })
    }
    target = next
  }
  const leaf = path[path.length - 1]
  if (UNSAFE_PATH.has(String(leaf))) {
    throw Object.assign(new Error('forbidden path segment'), { code: 'invalid-path' })
  }
  if (Array.isArray(target)) {
    if (!Number.isInteger(leaf) || leaf < 0 || leaf >= target.length) {
      throw Object.assign(new Error(`array index ${String(leaf)} is out of range`), { code: 'invalid-path' })
    }
  } else if (typeof target !== 'object' || target === null) {
    throw Object.assign(new Error('path does not resolve to an editable value'), { code: 'invalid-path' })
  }
  target[leaf] = value
  return slide
}

/** Shallow-merge `patch` into `slide` and normalise the result, keeping id. */
export function patchSlide(slide, patch) {
  const input = patch !== null && typeof patch === 'object' && !Array.isArray(patch) ? patch : {}
  const next = { ...slide, ...input, id: slide.id }
  return normalizeSlide(next)
}

/**
 * Apply one operation to a deck. The caller owns persistence and locking.
 * @param deck - current normalised deck (mutated no more than the operation).
 * @param op - operation object from the tool or UI.
 * @returns {{ deck: object, selected: number | undefined, message: string }}
 */
export function applyOperation(deck, op) {
  const operation = op !== null && typeof op === 'object' ? op : {}
  const type = operation.type
  let selected
  let message = ''
  const stamp = () => {
    deck.updatedAt = new Date().toISOString()
  }

  switch (type) {
    case 'set_title': {
      const title = text(operation.title, 200)
      if (title === '') throw Object.assign(new Error('title must not be empty'), { code: 'invalid-input' })
      deck.title = title
      message = `Renamed the deck to “${title}”`
      break
    }
    case 'set_theme': {
      if (!THEME_SET.has(operation.theme)) {
        throw Object.assign(new Error(`theme must be one of: ${THEME_IDS.join(', ')}`), { code: 'invalid-input' })
      }
      deck.theme = operation.theme
      message = `Switched the palette to ${operation.theme}`
      break
    }
    case 'set_field': {
      const index = slideAt(deck, operation.slide)
      const slide = deck.slides[index]
      setFieldPath(slide, operation.path, operation.value)
      deck.slides[index] = normalizeSlide(slide)
      selected = index
      message = `Updated slide ${index + 1}`
      break
    }
    case 'update_slide': {
      const index = slideAt(deck, operation.slide)
      deck.slides[index] = patchSlide(deck.slides[index], operation.data)
      selected = index
      message = `Updated slide ${index + 1}`
      break
    }
    case 'add_slide': {
      if (deck.slides.length >= MAX_SLIDES) {
        throw Object.assign(new Error(`the deck already has the maximum of ${MAX_SLIDES} slides`), { code: 'too-many-slides' })
      }
      const layout = LAYOUT_SET.has(operation.layout) ? operation.layout : 'bullets'
      let slide = normalizeSlide({ ...defaultSlide(layout), ...(operation.data ?? {}) })
      if (operation.after !== undefined && operation.after !== null) {
        const after = slideAt(deck, operation.after)
        if (operation.after >= deck.slides.length) {
          deck.slides.push(slide)
          selected = deck.slides.length - 1
        } else {
          deck.slides.splice(after + 1, 0, slide)
          selected = after + 1
        }
      } else {
        deck.slides.push(slide)
        selected = deck.slides.length - 1
      }
      message = `Added a ${layout} slide at position ${(selected ?? 0) + 1}`
      break
    }
    case 'duplicate_slide': {
      if (deck.slides.length >= MAX_SLIDES) {
        throw Object.assign(new Error(`the deck already has the maximum of ${MAX_SLIDES} slides`), { code: 'too-many-slides' })
      }
      const index = slideAt(deck, operation.slide)
      const clone = normalizeSlide({ ...deck.slides[index], id: slideId() })
      deck.slides.splice(index + 1, 0, clone)
      selected = index + 1
      message = `Duplicated slide ${index + 1}`
      break
    }
    case 'delete_slide': {
      const index = slideAt(deck, operation.slide)
      if (deck.slides.length <= 1) {
        throw Object.assign(new Error('a deck needs at least one slide'), { code: 'last-slide' })
      }
      deck.slides.splice(index, 1)
      selected = Math.min(index, deck.slides.length - 1)
      message = `Deleted slide ${index + 1}`
      break
    }
    case 'delete_slides': {
      if (!Array.isArray(operation.slides) || operation.slides.length === 0) {
        throw Object.assign(new Error('slides must be a non-empty array of 1-based slide numbers'), { code: 'invalid-input' })
      }
      const indices = new Set()
      for (const value of operation.slides) {
        indices.add(slideAt(deck, value))
      }
      if (deck.slides.length - indices.size <= 0) {
        throw Object.assign(new Error('a deck needs at least one slide'), { code: 'last-slide' })
      }
      const ordered = [...indices].sort((a, b) => a - b)
      const first = ordered[0]
      for (let i = ordered.length - 1; i >= 0; i -= 1) deck.slides.splice(ordered[i], 1)
      selected = Math.min(first, deck.slides.length - 1)
      message = indices.size === 1 ? 'Deleted 1 slide' : `Deleted ${indices.size} slides`
      break
    }
    case 'reorder_slides': {
      if (!Array.isArray(operation.order) || operation.order.length !== deck.slides.length) {
        throw Object.assign(new Error('order must list every slide id exactly once'), { code: 'invalid-input' })
      }
      const byId = new Map(deck.slides.map((slide) => [slide.id, slide]))
      const seen = new Set()
      const next = []
      for (const id of operation.order) {
        if (typeof id !== 'string' || seen.has(id) || !byId.has(id)) {
          throw Object.assign(new Error('order must be a permutation of the deck slide ids'), { code: 'invalid-input' })
        }
        seen.add(id)
        next.push(byId.get(id))
      }
      deck.slides = next
      message = 'Reordered the slides'
      break
    }
    case 'move_slide': {
      const from = slideAt(deck, operation.slide)
      const to = Number(operation.to)
      if (!Number.isInteger(to) || to < 1 || to > deck.slides.length) {
        throw Object.assign(new Error(`target position ${operation.to} is outside 1..${deck.slides.length}`), { code: 'slide-out-of-range' })
      }
      if (from === to - 1) {
        message = 'The slide is already at that position'
        selected = from
        break
      }
      const [moved] = deck.slides.splice(from, 1)
      deck.slides.splice(to - 1, 0, moved)
      selected = to - 1
      message = `Moved slide ${from + 1} to position ${to}`
      break
    }
    case 'new_deck': {
      const title = text(operation.title, 200) || '未命名演示文稿'
      const fresh = blankDeck(title)
      fresh.theme = THEME_SET.has(operation.theme) ? operation.theme : DEFAULT_THEME
      fresh.slides = [normalizeSlide({ ...defaultSlide('cover'), title })]
      fresh.createdAt = deck.createdAt
      fresh.version = deck.version
      fresh.updatedAt = new Date().toISOString()
      selected = 0
      message = 'Created a new deck'
      return { deck: fresh, selected, message }
    }
    default:
      throw Object.assign(new Error(`unknown operation type “${String(type)}”`), { code: 'invalid-operation' })
  }

  stamp()
  return { deck, selected, message }
}

/** A compact model-facing summary of a deck. */
export function summarizeDeck(deck) {
  return {
    title: deck.title,
    theme: deck.theme,
    slideCount: deck.slides.length,
    version: deck.version,
    slides: deck.slides.map((slide, index) => ({
      slide: index + 1,
      layout: slide.layout,
      title: slide.title || slide.quote || '',
    })),
  }
}
