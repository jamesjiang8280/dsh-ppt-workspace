import test from 'node:test'
import assert from 'node:assert/strict'
import { mkdir, mkdtemp, readdir, rm, stat, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PresentationService, safeFileName } from '../lib/deck-service.js'

function fixture() {
  const session = { id: 'session-test', header: { cwd: '' } }
  const ctx = {
    sessions: { get: (id) => (id === session.id ? session : undefined) },
    workingDirectory: { get: () => session.header.cwd },
  }
  const service = new PresentationService(ctx, { autoExportCreate: false })
  return { session, service }
}

test('create, edit, conflict and export a deck', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'dsh-ppt-test-'))
  try {
    const { session, service } = fixture()
    session.header.cwd = dir

    assert.equal(await service.getDeck(session.id), null)
    const created = await service.createDeck(session.id, {
      title: '测试 / 演示文稿',
      theme: 'navy',
      slides: [
        { layout: 'cover', title: '测试演示', subtitle: '副标题' },
        { layout: 'bullets', title: '要点', bullets: ['一', '二'] },
      ],
    })
    assert.equal(created.deck.slides.length, 2)
    assert.equal(created.deck.theme, 'navy')
    assert.equal(created.deck.version, 1)
    assert.equal(await service.getDeck(session.id).then((d) => d.version), 1)

    const added = await service.mutate(session.id, {
      expectedVersion: 1,
      operation: { type: 'add_slide', layout: 'cards', after: 2, data: { title: '卡片页' } },
    })
    assert.equal(added.deck.slides.length, 3)
    assert.equal(added.deck.slides[2].layout, 'cards')
    assert.equal(added.selected, 2)
    assert.equal(added.deck.version, 2)

    const edited = await service.mutate(session.id, {
      expectedVersion: 2,
      operation: { type: 'set_field', slide: 2, path: ['bullets', 1], value: '改后的第二点' },
    })
    assert.equal(edited.deck.slides[1].bullets[1], '改后的第二点')
    assert.equal(edited.deck.version, 3)

    await assert.rejects(
      service.mutate(session.id, {
        expectedVersion: 2,
        operation: { type: 'set_theme', theme: 'sand' },
      }),
      (error) => error.code === 'version-conflict' && error.status === 409,
    )

    const moved = await service.mutate(session.id, {
      expectedVersion: 3,
      operation: { type: 'move_slide', slide: 3, to: 1 },
    })
    assert.equal(moved.deck.slides[0].layout, 'cards')

    const exported = await service.exportDeck(session.id)
    assert.match(exported.relativePath, /\.pptx$/)
    assert.match(exported.fileName, /^测试 演示文稿\.pptx$/)
    const info = await stat(exported.absolutePath)
    assert.ok(info.size > 1000)
    assert.equal(exported.deck.exportedVersion, exported.deck.version)
    assert.equal(safeFileName('a/b:c*?'), 'a b c')
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})

test('last slide cannot be deleted and paths stay inside the workspace', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'dsh-ppt-test-'))
  try {
    const { session, service } = fixture()
    session.header.cwd = dir
    await service.createDeck(session.id, { slides: [{ layout: 'cover', title: 'Only' }] })
    await assert.rejects(
      service.mutate(session.id, { operation: { type: 'delete_slide', slide: 1 } }),
      (error) => error.code === 'last-slide',
    )
    await assert.rejects(
      service.exportDeck(session.id, { path: '../outside.pptx' }),
      (error) => error.code === 'path-outside-workspace',
    )
    const out = await service.exportDeck(session.id, { path: 'exports/deck' })
    assert.equal(out.relativePath, 'exports/deck.pptx')
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})

test('a corrupt deck can be quarantined and replaced', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'dsh-ppt-test-'))
  try {
    const { session, service } = fixture()
    session.header.cwd = dir
    const folder = join(dir, '.dsh', 'ppt', session.id)
    await mkdir(folder, { recursive: true })
    await writeFile(join(folder, 'deck.json'), '{ this is not json', 'utf8')
    await assert.rejects(service.getDeck(session.id), (error) => error.code === 'corrupt-deck')

    const created = await service.createDeck(session.id, { title: '恢复后的文稿', slides: [{ layout: 'cover', title: '恢复' }] })
    assert.equal(created.deck.title, '恢复后的文稿')
    assert.ok((await readdir(folder)).some((name) => name.startsWith('corrupt-')))

    await writeFile(join(folder, 'deck.json'), 'broken again', 'utf8')
    const blank = await service.mutate(session.id, {
      operation: {
        type: 'new_deck',
        title: 'Blank',
        slide: { layout: 'cover', eyebrow: 'PRESENTATION', title: 'Blank', subtitle: 'English starter' },
      },
    })
    assert.equal(blank.deck.slides[0].subtitle, 'English starter')
    assert.equal(blank.deck.title, 'Blank')
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})

test('duplicate, set_title and move update the deck', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'dsh-ppt-test-'))
  try {
    const { session, service } = fixture()
    session.header.cwd = dir
    await service.createDeck(session.id, {
      title: '旧标题',
      slides: [{ layout: 'cover', title: '旧标题' }, { layout: 'bullets', title: '第二页' }],
    })
    const renamed = await service.mutate(session.id, { operation: { type: 'set_title', title: '新标题' } })
    assert.equal(renamed.deck.title, '新标题')
    const duplicated = await service.mutate(session.id, { operation: { type: 'duplicate_slide', slide: 2 } })
    assert.equal(duplicated.deck.slides.length, 3)
    assert.equal(duplicated.deck.slides[2].title, '第二页')
    assert.notEqual(duplicated.deck.slides[2].id, duplicated.deck.slides[1].id)
    const moved = await service.mutate(session.id, { operation: { type: 'move_slide', slide: 3, to: 1 } })
    assert.equal(moved.deck.slides[0].title, '第二页')
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})

test('bulk deletion removes selected pages and keeps the deck valid', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'dsh-ppt-test-'))
  try {
    const { session, service } = fixture()
    session.header.cwd = dir
    await service.createDeck(session.id, {
      slides: [1, 2, 3, 4, 5].map((n) => ({ layout: 'bullets', title: `Page ${n}` })),
    })
    const removed = await service.mutate(session.id, {
      operation: { type: 'delete_slides', slides: [2, 4, 4] },
    })
    assert.deepEqual(removed.deck.slides.map((slide) => slide.title), ['Page 1', 'Page 3', 'Page 5'])
    assert.equal(removed.selected, 1)
    await assert.rejects(
      service.mutate(session.id, { operation: { type: 'delete_slides', slides: [1, 2, 3] } }),
      (error) => error.code === 'last-slide',
    )
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})

test('reorder_slides accepts exactly the current slide ids', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'dsh-ppt-test-'))
  try {
    const { session, service } = fixture()
    session.header.cwd = dir
    await service.createDeck(session.id, {
      slides: [1, 2, 3, 4].map((n) => ({ layout: 'bullets', title: `Page ${n}` })),
    })
    const before = await service.getDeck(session.id)
    const order = [before.slides[2].id, before.slides[0].id, before.slides[3].id, before.slides[1].id]
    const reordered = await service.mutate(session.id, { operation: { type: 'reorder_slides', order } })
    assert.deepEqual(reordered.deck.slides.map((slide) => slide.title), ['Page 3', 'Page 1', 'Page 4', 'Page 2'])
    await assert.rejects(
      service.mutate(session.id, { operation: { type: 'reorder_slides', order: [before.slides[0].id] } }),
      (error) => error.code === 'invalid-input',
    )
    await assert.rejects(
      service.mutate(session.id, { operation: { type: 'reorder_slides', order: [before.slides[0].id, before.slides[0].id, before.slides[1].id, before.slides[2].id] } }),
      (error) => error.code === 'invalid-input',
    )
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})
