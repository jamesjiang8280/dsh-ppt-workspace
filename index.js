/**
 * dsh-ppt-workspace — Host half.
 *
 * Adds:
 * - the `ppt_deck` tool that creates and edits a structured presentation;
 * - session-scoped HTTP routes consumed by the browser slide workspace;
 * - the shared service that keeps both paths on the same on-disk deck.
 *
 * Decks live under `<workspace>/.dsh/ppt/<sessionId>/deck.json`; exports land
 * in the conversation's working directory as editable `.pptx` files.
 */
import { readFile } from 'node:fs/promises'
import { randomUUID } from 'node:crypto'
import { LAYOUTS, LAYOUT_LABELS, THEME_IDS, summarizeDeck, slideAt } from './lib/model.js'
import { DeckError, PresentationService, statusOf } from './lib/deck-service.js'
import { authorityVerdict, readJsonBody } from './lib/http-fence.js'

export const name = 'dsh-ppt-workspace'
export const inject = ['tools', 'systemPrompt', 'sessions', 'webServer', 'sessionController', 'workingDirectory']

const API = '/dsh-ppt/api'

const JSON_HEADERS = {
  'content-type': 'application/json; charset=utf-8',
  'cache-control': 'no-store',
}

function sendJson(response, status, body) {
  if (response.headersSent) {
    response.end()
    return
  }
  response.writeHead(status, JSON_HEADERS)
  response.end(JSON.stringify(body))
}

function method(request) {
  return String(request?.method ?? 'GET').toUpperCase()
}

function queryOf(request) {
  try {
    return new URL(request.url ?? '/', 'http://dsh.local').searchParams
  } catch {
    return new URLSearchParams()
  }
}

function sessionIdOf(value) {
  if (typeof value !== 'string' || value.trim() === '' || value.length > 300) {
    throw new DeckError('missing-session', 'A conversation id is required.', 400)
  }
  return value.trim()
}

function slidePositions(value) {
  if (value === undefined || value === null || value === '') return undefined
  const number = Number(value)
  if (!Number.isInteger(number) || number < 1) {
    throw new DeckError('invalid-slide', 'Slide numbers are 1-based integers.', 400)
  }
  return number
}

/** Build the natural-language prompt sent by the workspace chat box. */
function editPrompt(deck, text, slide, language) {
  const english = typeof language === 'string' && /^en/i.test(language)
  if (deck === null) {
    return english
      ? `[Slide workspace] Use the ppt_deck tool to create and edit a presentation.\n${text}`
      : `[PPT 工作台] 请直接使用 ppt_deck 工具创建并编辑演示文稿。\n${text}`
  }
  let context = english
    ? `[Slide workspace] Current deck “${deck.title}”, ${deck.slides.length} pages`
    : `[PPT 工作台] 当前演示文稿《${deck.title}》，共 ${deck.slides.length} 页`
  if (slide !== undefined) {
    const index = slideAt(deck, slide)
    const current = deck.slides[index]
    context += english
      ? `, viewing page ${slide} (layout ${current.layout})`
      : `，正在查看第 ${slide} 页（版式 ${current.layout}）`
  }
  return english
    ? `${context}. The user may have edited the deck by hand; read the latest deck or slide with ppt_deck first, then make the following change and briefly say what changed:\n${text}`
    : `${context}。界面里可能已有手动修改，请先用 ppt_deck read 读取最新的演示文稿或当前页，再使用 ppt_deck 工具完成下面的修改，完成后简要说明改了什么：\n${text}`
}

/** Register tools, routes, and the shared host service. */
export function apply(ctx, config = {}) {
  const service = new PresentationService(ctx, config)

  ctx.systemPrompt.section({
    name: 'tool:ppt_deck',
    order: 110,
    text: 'When the ppt_deck tool is available and the user asks for slides, a deck, or a PPT, use it to create and edit the presentation instead of writing a .pptx with another tool. The Slide workspace in the right sidebar updates live; continue using ppt_deck for revisions. Call action "export" when the user wants the finished .pptx file.',
  })

  ctx.tools.register({
    name: 'ppt_deck',
    description: [
      'Create and edit the presentation shown in the Slide workspace. The deck is editable in PowerPoint and updates live in the right sidebar.',
      '',
      'Actions:',
      '- create: replace the current deck with a new one. Pass title, optional theme, and slides. If slides is omitted the deck starts with a cover.',
      '- read: inspect the deck. Pass slide to read one slide; otherwise the full deck is returned.',
      '- update_slide: change fields of one slide (1-based). `data` is merged into the slide; arrays replace the old array. Include layout to change the layout.',
      '- add_slide: add a slide; pass layout and optional data. `after` inserts after that slide, otherwise the slide is appended.',
      '- duplicate_slide, delete_slide, move_slide: reorganise pages. move_slide takes slide and to.',
      '- delete_slides: remove several slides at once. Pass slide_numbers as an array of 1-based slide numbers.',
      '- reorder_slides: reorder the whole deck. Pass order, the complete list of slide IDs in the desired order (read the deck first to get IDs).',
      '- set_theme, set_title: change the palette or deck name.',
      '- export: write the editable .pptx into the conversation workspace. Optional path must stay inside that workspace.',
      '',
      'Themes: ' + THEME_IDS.join(', ') + '.',
      'Layouts and fields:',
      '- cover: eyebrow, title, subtitle, meta',
      '- section: eyebrow, title, subtitle',
      '- bullets: eyebrow, title, subtitle, bullets (string array, 2-5 recommended)',
      '- cards: eyebrow, title, subtitle, cards ({tag?, title, body}; 2-4 recommended)',
      '- timeline: eyebrow, title, subtitle, steps ({tag?, title, body}; 2-5 recommended)',
      '- metrics: eyebrow, title, subtitle, stats ({value, label, note?}; 2-4 recommended)',
      '- two-column: eyebrow, title, subtitle, left and right ({title, bullets[]})',
      '- quote: eyebrow, quote, attribution',
      '- closing: eyebrow, title, subtitle',
      '',
      'Use concise titles and short bullet bodies. Use add_slide after reading the deck if you need to add more than one page. The user may have edited the deck by hand since your last turn: read the current slide or deck before a content edit. Defaults are placeholders; supply slide content in the user\'s language. Always export at the end when the user asked for a file.',
    ].join('\n'),
    parameters: {
      type: 'object',
      properties: {
        action: {
          type: 'string',
          enum: ['create', 'read', 'update_slide', 'add_slide', 'delete_slide', 'delete_slides', 'duplicate_slide', 'move_slide', 'reorder_slides', 'set_theme', 'set_title', 'export'],
          description: 'Operation to perform.',
        },
        title: { type: 'string', description: 'Deck title for create/set_title.' },
        theme: { type: 'string', enum: THEME_IDS, description: 'Palette for create/set_theme.' },
        slides: {
          type: 'array', items: { type: 'object', additionalProperties: true },
          description: 'For create: an array of slide objects using the documented layouts.',
        },
        slide: { type: 'integer', minimum: 1, description: '1-based slide number for read/update/add/delete/duplicate/move.' },
        slide_numbers: {
          type: 'array', items: { type: 'integer', minimum: 1 },
          description: 'For delete_slides: the 1-based slide numbers to remove together.',
        },
        data: { type: 'object', additionalProperties: true, description: 'For update_slide/add_slide: fields to merge into the slide.' },
        layout: { type: 'string', enum: LAYOUTS, description: 'For add_slide: layout name.' },
        after: { type: 'integer', minimum: 1, description: 'For add_slide: insert after this 1-based slide; omit to append.' },
        to: { type: 'integer', minimum: 1, description: 'For move_slide: destination 1-based position.' },
        order: {
          type: 'array', items: { type: 'string' },
          description: 'For reorder_slides: every slide ID, once, in the desired order.',
        },
        path: { type: 'string', description: 'For export: optional .pptx path inside the conversation workspace.' },
      },
      required: ['action'],
      additionalProperties: false,
    },
    output: {
      schema: { type: 'object', additionalProperties: true },
      render: (_args, value) => [{ type: 'text', text: JSON.stringify(value, null, 2) }],
    },
    timeoutMs: 120_000,
    isConcurrencySafe: () => false,
    async execute(args, exec) {
      const sessionId = exec.agent?.session?.id
      const session = exec.agent?.session
      if (sessionId === undefined || session === undefined) {
        throw new Error('ppt_deck needs a conversation context.')
      }
      const action = String(args.action ?? '')

      const finish = (payload) => ({ ok: true, action, ...payload })

      if (action === 'create') {
        const { deck, previousVersion } = await service.createDeck(sessionId, {
          title: args.title,
          theme: args.theme,
          slides: args.slides,
        }, session)
        const exported = await service.maybeExportAfterCreate(sessionId, session)
        return finish({
          message: 'Created the presentation.',
          title: deck.title,
          theme: deck.theme,
          version: deck.version,
          previousVersion,
          slideCount: deck.slides.length,
          summary: summarizeDeck(deck),
          ...(exported === null ? {} : { exportPath: exported.relativePath, fileName: exported.fileName }),
        })
      }

      if (action === 'read') {
        const deck = await service.getDeck(sessionId, session)
        if (deck === null) {
          return { ok: false, action, message: 'No presentation exists in this conversation yet. Use action "create" first.' }
        }
        const position = slidePositions(args.slide)
        if (position === undefined) {
          return finish({
            message: `Read ${deck.slides.length} slides.`,
            title: deck.title,
            theme: deck.theme,
            version: deck.version,
            slideCount: deck.slides.length,
            summary: summarizeDeck(deck),
            deck,
          })
        }
        const index = slideAt(deck, position)
        return finish({
          message: `Read slide ${position}.`,
          title: deck.title,
          theme: deck.theme,
          version: deck.version,
          slideCount: deck.slides.length,
          summary: summarizeDeck(deck),
          slide: deck.slides[index],
        })
      }

      if (action === 'export') {
        const result = await service.exportDeck(sessionId, { path: args.path }, session)
        return finish({
          message: 'Exported the editable PowerPoint file.',
          title: result.deck.title,
          theme: result.deck.theme,
          version: result.deck.version,
          slideCount: result.deck.slides.length,
          exportPath: result.relativePath,
          fileName: result.fileName,
          bytes: result.bytes,
        })
      }

      if (action === 'set_title') {
        const result = await service.mutate(sessionId, { operation: { type: 'set_title', title: args.title } }, session)
        return finish({
          message: result.message, title: result.deck.title, theme: result.deck.theme, version: result.deck.version,
          slideCount: result.deck.slides.length, summary: summarizeDeck(result.deck),
        })
      }

      if (action === 'set_theme') {
        const result = await service.mutate(sessionId, { operation: { type: 'set_theme', theme: args.theme } }, session)
        return finish({
          message: result.message, title: result.deck.title, theme: result.deck.theme, version: result.deck.version,
          slideCount: result.deck.slides.length, summary: summarizeDeck(result.deck),
        })
      }

      if (action === 'update_slide') {
        const position = slidePositions(args.slide)
        if (position === undefined) throw new Error('"slide" is required for update_slide.')
        const data = args.data !== null && typeof args.data === 'object' && !Array.isArray(args.data) ? args.data : {}
        if (Object.keys(data).length === 0) throw new Error('"data" with at least one field is required for update_slide.')
        const result = await service.mutate(sessionId, { operation: { type: 'update_slide', slide: position, data } }, session)
        const index = result.selected ?? slideAt(result.deck, position)
        return finish({
          message: result.message, title: result.deck.title, theme: result.deck.theme, version: result.deck.version,
          slideCount: result.deck.slides.length, summary: summarizeDeck(result.deck), slide: result.deck.slides[index],
        })
      }

      if (action === 'add_slide') {
        const layout = typeof args.layout === 'string' ? args.layout : 'bullets'
        if (!LAYOUTS.includes(layout)) {
          throw new Error(`layout must be one of: ${LAYOUTS.join(', ')}`)
        }
        const data = args.data !== null && typeof args.data === 'object' && !Array.isArray(args.data) ? args.data : {}
        const result = await service.mutate(sessionId, {
          operation: { type: 'add_slide', layout, after: args.after, data },
        }, session)
        const index = result.selected ?? result.deck.slides.length - 1
        return finish({
          message: result.message, title: result.deck.title, theme: result.deck.theme, version: result.deck.version,
          slideCount: result.deck.slides.length, summary: summarizeDeck(result.deck), slide: result.deck.slides[index],
        })
      }

      if (action === 'delete_slide') {
        const position = slidePositions(args.slide)
        if (position === undefined) throw new Error('"slide" is required for delete_slide.')
        const result = await service.mutate(sessionId, { operation: { type: 'delete_slide', slide: position } }, session)
        return finish({
          message: result.message, title: result.deck.title, theme: result.deck.theme, version: result.deck.version,
          slideCount: result.deck.slides.length, summary: summarizeDeck(result.deck), selected: result.selected,
        })
      }

      if (action === 'delete_slides') {
        const numbers = Array.isArray(args.slide_numbers) ? args.slide_numbers : []
        if (numbers.length === 0) throw new Error('"slide_numbers" must be a non-empty array for delete_slides.')
        const result = await service.mutate(sessionId, { operation: { type: 'delete_slides', slides: numbers } }, session)
        return finish({
          message: result.message, title: result.deck.title, theme: result.deck.theme, version: result.deck.version,
          slideCount: result.deck.slides.length, summary: summarizeDeck(result.deck), selected: result.selected,
        })
      }

      if (action === 'duplicate_slide') {
        const position = slidePositions(args.slide)
        if (position === undefined) throw new Error('"slide" is required for duplicate_slide.')
        const result = await service.mutate(sessionId, { operation: { type: 'duplicate_slide', slide: position } }, session)
        return finish({
          message: result.message, title: result.deck.title, theme: result.deck.theme, version: result.deck.version,
          slideCount: result.deck.slides.length, summary: summarizeDeck(result.deck), slide: result.deck.slides[result.selected],
        })
      }

      if (action === 'reorder_slides') {
        const order = Array.isArray(args.order) ? args.order : []
        if (order.length === 0) throw new Error('"order" must be a non-empty array of slide IDs for reorder_slides.')
        const result = await service.mutate(sessionId, { operation: { type: 'reorder_slides', order } }, session)
        return finish({
          message: result.message, title: result.deck.title, theme: result.deck.theme, version: result.deck.version,
          slideCount: result.deck.slides.length, summary: summarizeDeck(result.deck),
        })
      }

      if (action === 'move_slide') {
        const position = slidePositions(args.slide)
        if (position === undefined) throw new Error('"slide" is required for move_slide.')
        if (!Number.isInteger(args.to)) throw new Error('"to" is required for move_slide.')
        const result = await service.mutate(sessionId, { operation: { type: 'move_slide', slide: position, to: args.to } }, session)
        return finish({
          message: result.message, title: result.deck.title, theme: result.deck.theme, version: result.deck.version,
          slideCount: result.deck.slides.length, summary: summarizeDeck(result.deck), selected: result.selected,
        })
      }

      throw new Error(`Invalid action "${action}". Available actions: create, read, update_slide, add_slide, delete_slide, delete_slides, duplicate_slide, move_slide, reorder_slides, set_theme, set_title, export.`)
    },
  })

  ctx.effect(
    () => ctx.webServer.register({
      kind: 'exact',
      path: `${API}/status`,
      handler: (request, response) => handleRequest(ctx, service, request, response, 'status'),
    }),
    'dsh-ppt-workspace: status route',
  )
  ctx.effect(
    () => ctx.webServer.register({
      kind: 'exact',
      path: `${API}/deck`,
      handler: (request, response) => handleRequest(ctx, service, request, response, 'deck'),
    }),
    'dsh-ppt-workspace: deck route',
  )
  ctx.effect(
    () => ctx.webServer.register({
      kind: 'exact',
      path: `${API}/mutate`,
      handler: (request, response) => handleRequest(ctx, service, request, response, 'mutate'),
    }),
    'dsh-ppt-workspace: mutate route',
  )
  ctx.effect(
    () => ctx.webServer.register({
      kind: 'exact',
      path: `${API}/export`,
      handler: (request, response) => handleRequest(ctx, service, request, response, 'export'),
    }),
    'dsh-ppt-workspace: export route',
  )
  ctx.effect(
    () => ctx.webServer.register({
      kind: 'exact',
      path: `${API}/download`,
      handler: (request, response) => handleRequest(ctx, service, request, response, 'download'),
    }),
    'dsh-ppt-workspace: download route',
  )
  ctx.effect(
    () => ctx.webServer.register({
      kind: 'exact',
      path: `${API}/prompt`,
      handler: (request, response) => handleRequest(ctx, service, request, response, 'prompt'),
    }),
    'dsh-ppt-workspace: prompt route',
  )
}

async function handleRequest(ctx, service, request, response, kind) {
  const verdict = authorityVerdict(request)
  if (!verdict.ok) return sendJson(response, verdict.status, verdict)
  const verb = method(request)
  try {
    switch (kind) {
      case 'status': {
        if (verb !== 'GET') return sendJson(response, 405, { ok: false, code: 'method', message: 'GET only' })
        const sessionId = sessionIdOf(queryOf(request).get('sessionId'))
        const deck = await service.getDeck(sessionId)
        return sendJson(response, 200, { ok: true, ...statusOf(deck), sessionId })
      }
      case 'deck': {
        if (verb !== 'GET') return sendJson(response, 405, { ok: false, code: 'method', message: 'GET only' })
        const sessionId = sessionIdOf(queryOf(request).get('sessionId'))
        const deck = await service.getDeck(sessionId)
        return sendJson(response, 200, { ok: true, sessionId, deck })
      }
      case 'mutate': {
        if (verb !== 'POST') return sendJson(response, 405, { ok: false, code: 'method', message: 'POST only' })
        if (!acceptsJson(request)) return sendJson(response, 415, { ok: false, code: 'media-type', message: 'Use application/json.' })
        const body = await readJsonBody(request, 512 * 1024)
        if (!body.ok) return sendJson(response, body.status, { ok: false, code: body.code, message: body.message })
        const { sessionId: rawSession, ...input } = body.value
        const sessionId = sessionIdOf(rawSession)
        const result = await service.mutate(sessionId, input)
        return sendJson(response, 200, {
          ok: true,
          sessionId,
          deck: result.deck,
          selected: result.selected,
          message: result.message,
        })
      }
      case 'export': {
        if (verb !== 'POST') return sendJson(response, 405, { ok: false, code: 'method', message: 'POST only' })
        if (!acceptsJson(request)) return sendJson(response, 415, { ok: false, code: 'media-type', message: 'Use application/json.' })
        const body = await readJsonBody(request, 128 * 1024)
        if (!body.ok) return sendJson(response, body.status, { ok: false, code: body.code, message: body.message })
        const { sessionId: rawSession, ...input } = body.value
        const sessionId = sessionIdOf(rawSession)
        const result = await service.exportDeck(sessionId, input)
        return sendJson(response, 200, {
          ok: true,
          sessionId,
          deck: result.deck,
          fileName: result.fileName,
          relativePath: result.relativePath,
          bytes: result.bytes,
          downloadUrl: `${API}/download?sessionId=${encodeURIComponent(sessionId)}`,
        })
      }
      case 'download': {
        if (verb !== 'GET') return sendJson(response, 405, { ok: false, code: 'method', message: 'GET only' })
        const sessionId = sessionIdOf(queryOf(request).get('sessionId'))
        const result = await service.exportDeck(sessionId, {})
        const bytes = await readFile(result.absolutePath)
        response.writeHead(200, {
          'content-type': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
          'content-length': String(bytes.length),
          'content-disposition': `attachment; filename="presentation.pptx"; filename*=UTF-8''${encodeURIComponent(result.fileName)}`,
          'cache-control': 'no-store',
        })
        response.end(bytes)
        return
      }
      case 'prompt': {
        if (verb !== 'POST') return sendJson(response, 405, { ok: false, code: 'method', message: 'POST only' })
        if (!acceptsJson(request)) return sendJson(response, 415, { ok: false, code: 'media-type', message: 'Use application/json.' })
        const body = await readJsonBody(request, 64 * 1024)
        if (!body.ok) return sendJson(response, body.status, { ok: false, code: body.code, message: body.message })
        const sessionId = sessionIdOf(body.value.sessionId)
        const text = typeof body.value.text === 'string' ? body.value.text.trim() : ''
        if (text === '') return sendJson(response, 400, { ok: false, code: 'empty-prompt', message: 'Describe the change you want.' })
        if (text.length > 6000) return sendJson(response, 413, { ok: false, code: 'prompt-too-long', message: 'The request is too long.' })
        let deck = null
        try {
          deck = await service.getDeck(sessionId)
        } catch {
          // A cold or unavailable conversation can still receive a prompt; the
          // agent will create the deck through the tool.
        }
        const position = slidePositions(body.value.slide)
        const message = editPrompt(deck, text, position, body.value.lang)
        await ctx.sessionController.prompt({
          requestId: randomUUID(),
          sessionId,
          mode: 'queue',
          content: [{ type: 'text', text: message }],
        }, AbortSignal.timeout(30_000))
        return sendJson(response, 200, {
          ok: true,
          accepted: true,
          message: 'The request was sent to the conversation.',
          prompt: message,
        })
      }
      default:
        return sendJson(response, 404, { ok: false, code: 'not-found', message: 'Unknown route.' })
    }
  } catch (error) {
    if (error instanceof DeckError) {
      return sendJson(response, error.status, {
        ok: false,
        code: error.code,
        message: error.message,
        ...(error.currentVersion === undefined ? {} : { currentVersion: error.currentVersion }),
      })
    }
    if (error && typeof error.code === 'string' && [
      'slide-out-of-range', 'invalid-path', 'invalid-input', 'invalid-operation', 'too-many-slides', 'last-slide',
    ].includes(error.code)) {
      return sendJson(response, error.status ?? 400, { ok: false, code: error.code, message: error.message })
    }
    try {
      ctx.logger?.warn?.(`dsh-ppt-workspace: ${kind} request failed`, error)
    } catch {
      // Logging must never hide the result.
    }
    return sendJson(response, 500, { ok: false, code: 'internal', message: String(error?.message ?? error) })
  }
}

function acceptsJson(request) {
  const type = request?.headers?.['content-type']
  return typeof type === 'string' && type.toLowerCase().includes('application/json')
}
