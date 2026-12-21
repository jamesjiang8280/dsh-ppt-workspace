import test from 'node:test'
import assert from 'node:assert/strict'
import { Readable } from 'node:stream'
import { mkdtemp, rm, stat } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { apply } from '../index.js'

function request(body, { method = 'GET', url, headers = {} } = {}) {
  const req = Readable.from(body === undefined ? [] : [Buffer.from(JSON.stringify(body))])
  req.method = method
  req.url = url
  req.headers = { host: '127.0.0.1:3080', origin: 'http://127.0.0.1:3080', ...headers }
  return req
}

function response() {
  const chunks = []
  const res = {
    status: 0,
    headers: undefined,
    headersSent: false,
    ended: false,
    writeHead(status, headers) {
      this.status = status
      this.headers = headers
      this.headersSent = true
    },
    end(part) {
      if (part !== undefined) chunks.push(Buffer.from(part))
      this.ended = true
    },
    get bytes() { return Buffer.concat(chunks) },
  }
  return res
}

async function call(route, req) {
  const res = response()
  await route.handler(req, res)
  return res
}

test('registered tool and HTTP routes share one deck', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'dsh-ppt-plugin-'))
  try {
    const session = { id: 'session-abc', header: { cwd: dir } }
    const routes = new Map()
    const tools = new Map()
    const prompts = []
    const ctx = {
      sessions: { get: (id) => (id === session.id ? session : undefined) },
      workingDirectory: { get: () => session.header.cwd },
      systemPrompt: { section: () => () => {} },
      tools: { register: (tool) => { tools.set(tool.name, tool); return () => {} } },
      webServer: { register: (route) => { routes.set(route.path, route); return () => {} } },
      sessionController: { prompt: async (request) => { prompts.push(request); return { accepted: true } } },
      logger: { warn: () => {} },
      effect: (fn) => { fn(); return () => {} },
    }
    apply(ctx)
    assert.ok(tools.has('ppt_deck'))
    assert.ok(routes.has('/dsh-ppt/api/status'))
    assert.ok(routes.has('/dsh-ppt/api/deck'))
    assert.ok(routes.has('/dsh-ppt/api/mutate'))
    assert.ok(routes.has('/dsh-ppt/api/export'))
    assert.ok(routes.has('/dsh-ppt/api/download'))
    assert.ok(routes.has('/dsh-ppt/api/prompt'))

    const tool = tools.get('ppt_deck')
    const exec = { agent: { session }, signal: new AbortController().signal }
    const created = await tool.execute({
      action: 'create', title: 'API 测试', slides: [
        { layout: 'cover', title: 'API 测试', subtitle: '验证工具与路由共用状态' },
        { layout: 'bullets', title: '要点', bullets: ['一', '二'] },
      ],
    }, exec)
    assert.equal(created.ok, true)
    assert.equal(created.slideCount, 2)
    assert.equal(created.exportPath, 'API 测试.pptx')

    const status = await call(routes.get('/dsh-ppt/api/status'), request(undefined, {
      url: `/dsh-ppt/api/status?sessionId=${session.id}`,
    }))
    assert.equal(status.status, 200)
    assert.equal(JSON.parse(status.bytes).exists, true)
    assert.equal(JSON.parse(status.bytes).slideCount, 2)

    const forbidden = await call(routes.get('/dsh-ppt/api/status'), request(undefined, {
      url: `/dsh-ppt/api/status?sessionId=${session.id}`, headers: { host: 'example.test', origin: 'http://example.test' },
    }))
    assert.equal(forbidden.status, 403)

    const mutated = await call(routes.get('/dsh-ppt/api/mutate'), request({
      sessionId: session.id, expectedVersion: 1, operation: { type: 'set_theme', theme: 'navy' },
    }, { method: 'POST', url: '/dsh-ppt/api/mutate', headers: { 'content-type': 'application/json' } }))
    assert.equal(mutated.status, 200)
    const mutatedJson = JSON.parse(mutated.bytes)
    assert.equal(mutatedJson.deck.theme, 'navy')
    assert.equal(mutatedJson.deck.version, 2)

    const prompted = await call(routes.get('/dsh-ppt/api/prompt'), request({
      sessionId: session.id, text: '把第二页改得更简洁', slide: 2,
    }, { method: 'POST', url: '/dsh-ppt/api/prompt', headers: { 'content-type': 'application/json' } }))
    assert.equal(prompted.status, 200)
    assert.equal(prompts.length, 1)
    assert.match(prompts[0].content[0].text, /ppt_deck/)
    assert.match(prompts[0].content[0].text, /第二页改得更简洁/)

    const englishPrompt = await call(routes.get('/dsh-ppt/api/prompt'), request({
      sessionId: session.id, text: 'Tighten page two', slide: 2, lang: 'en',
    }, { method: 'POST', url: '/dsh-ppt/api/prompt', headers: { 'content-type': 'application/json' } }))
    assert.equal(englishPrompt.status, 200)
    assert.match(prompts[1].content[0].text, /^\[Slide workspace\]/)
    assert.match(prompts[1].content[0].text, /Tighten page two/)

    const exported = await call(routes.get('/dsh-ppt/api/export'), request({
      sessionId: session.id,
    }, { method: 'POST', url: '/dsh-ppt/api/export', headers: { 'content-type': 'application/json' } }))
    assert.equal(exported.status, 200)
    assert.equal(JSON.parse(exported.bytes).relativePath, 'API 测试.pptx')

    const download = await call(routes.get('/dsh-ppt/api/download'), request(undefined, {
      url: `/dsh-ppt/api/download?sessionId=${session.id}`,
    }))
    assert.equal(download.status, 200)
    assert.match(download.headers['content-type'], /presentationml/)
    assert.match(download.headers['content-disposition'], /attachment/)
    assert.ok(download.bytes.length > 1000)
    const file = await stat(join(dir, 'API 测试.pptx'))
    assert.ok(file.size > 1000)

    const current = await tool.execute({ action: 'read' }, exec)
    const reverseOrder = current.deck.slides.map((slide) => slide.id).reverse()
    const reordered = await tool.execute({ action: 'reorder_slides', order: reverseOrder }, exec)
    assert.equal(reordered.ok, true)
    assert.deepEqual(reordered.summary.slides.map((slide) => slide.slide), [1, 2])
    assert.equal(reordered.summary.slides[0].title, '要点')

    const afterBulkDelete = await tool.execute({ action: 'delete_slides', slide_numbers: [2] }, exec)
    assert.equal(afterBulkDelete.ok, true)
    assert.equal(afterBulkDelete.slideCount, 1)
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})
