/**
 * Persistent deck storage and shared operations for the slide workspace.
 *
 * The Chat tool and the browser editor call the same methods. UI edits carry
 * an expected version so a background agent edit is never silently overwritten;
 * agent edits intentionally take the latest state.
 */
import { mkdir, readFile, rename, stat, writeFile } from 'node:fs/promises'
import { randomUUID } from 'node:crypto'
import { basename, dirname, extname, relative, resolve, sep } from 'node:path'
import {
  THEME_IDS, applyOperation, blankDeck, buildDeck, defaultSlide, normalizeDeck, normalizeSlide,
  summarizeDeck, slideAt,
} from './model.js'
import { buildPptx } from './pptx.js'

/** Error that carries an HTTP-style status and a stable machine code. */
export class DeckError extends Error {
  constructor(code, message, status = 400) {
    super(message)
    this.name = 'DeckError'
    this.code = code
    this.status = status
  }
}

/** Keep deck folders and exported files inside the requested directory. */
function inside(root, target) {
  const rel = relative(root, target)
  return rel === '' || (!rel.startsWith('..') && !rel.startsWith(sep))
}

/** A filename a desktop OS accepts; keeps CJK characters. */
export function safeFileName(value, fallback = '演示文稿') {
  const cleaned = String(value ?? '')
    .replace(/[\u0000-\u001f\u007f]/g, ' ')
    .replace(/[\\/:*?"<>|]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^[. ]+|[. ]+$/g, '')
    .slice(0, 80)
  return cleaned === '' ? fallback : cleaned
}

/** Describe a deck for the launcher pill without sending every slide. */
export function statusOf(deck) {
  if (deck === null) return { exists: false }
  return {
    exists: true,
    id: deck.id,
    title: deck.title,
    theme: deck.theme,
    slideCount: deck.slides.length,
    version: deck.version,
    updatedAt: deck.updatedAt,
    exportedVersion: deck.exportedVersion,
    exportPath: deck.exportPath,
  }
}

export class PresentationService {
  /**
   * @param ctx - Host context carrying sessions and (optionally) workingDirectory.
   * @param config - plugin configuration; currently only `autoExportCreate`.
   */
  constructor(ctx, config = {}) {
    this.ctx = ctx
    this.config = config
    this.locks = new Map()
  }

  /** @returns the Session, from the caller or the live session store. */
  session(sessionId, session) {
    if (session !== undefined && session !== null) return session
    const found = this.ctx.sessions.get(sessionId)
    if (found === undefined) {
      throw new DeckError('session-not-open', 'This conversation is not open in the current DSH process.', 404)
    }
    return found
  }

  storageCwd(session) {
    const cwd = session?.header?.cwd ?? this.ctx.workingDirectory?.get?.(session)
    if (typeof cwd !== 'string' || cwd === '') {
      throw new DeckError('no-workspace', 'This conversation has no working directory.', 400)
    }
    return cwd
  }

  exportCwd(session) {
    const cwd = this.ctx.workingDirectory?.get?.(session) ?? session?.header?.cwd
    if (typeof cwd !== 'string' || cwd === '') {
      throw new DeckError('no-workspace', 'This conversation has no working directory.', 400)
    }
    return cwd
  }

  folder(sessionId, session) {
    const safeId = String(sessionId).replace(/[^A-Za-z0-9._-]/g, '_').slice(0, 160)
    return resolve(this.storageCwd(session), '.dsh', 'ppt', safeId)
  }

  file(sessionId, session) {
    return resolve(this.folder(sessionId, session), 'deck.json')
  }

  /** Serialise every write through this session's queue. */
  async locked(sessionId, task) {
    const previous = this.locks.get(sessionId) ?? Promise.resolve()
    const current = previous.catch(() => {}).then(task)
    this.locks.set(sessionId, current)
    try {
      return await current
    } finally {
      if (this.locks.get(sessionId) === current) this.locks.delete(sessionId)
    }
  }

  async read(sessionId, session) {
    const target = this.file(sessionId, this.session(sessionId, session))
    let raw
    try {
      raw = await readFile(target, 'utf8')
    } catch (error) {
      if (error?.code === 'ENOENT') return null
      throw error
    }
    try {
      return normalizeDeck(JSON.parse(raw))
    } catch {
      throw new DeckError('corrupt-deck', 'The saved deck file is unreadable; create a new deck to continue.', 422)
    }
  }

  async write(sessionId, session, deck) {
    const folder = this.folder(sessionId, session)
    await mkdir(folder, { recursive: true })
    const target = this.file(sessionId, this.session(sessionId, session))
    const temp = resolve(folder, `.deck-${process.pid}-${randomUUID()}.tmp`)
    await writeFile(temp, `${JSON.stringify(deck, null, 2)}\n`, 'utf8')
    await rename(temp, target)
    return deck
  }

  /** Keep a readable copy of a deck file that could not be parsed. */
  async quarantine(sessionId, session) {
    const target = this.file(sessionId, this.session(sessionId, session))
    const backup = resolve(dirname(target), `corrupt-${Date.now()}.deck.json`)
    try {
      await rename(target, backup)
      return backup
    } catch {
      return null
    }
  }

  async getDeck(sessionId, session) {
    return this.locked(sessionId, () => this.read(sessionId, session))
  }

  /** Replace the session's deck with one built from tool arguments. */
  async createDeck(sessionId, input = {}, session) {
    return this.locked(sessionId, async () => {
      const target = this.session(sessionId, session)
      let previous = null
      try {
        previous = await this.read(sessionId, target)
      } catch (error) {
        if (error?.code !== 'corrupt-deck') throw error
        await this.quarantine(sessionId, target)
      }
      const deck = buildDeck(input)
      deck.version = previous === null ? 1 : previous.version + 1
      deck.createdAt = previous?.createdAt ?? new Date().toISOString()
      deck.updatedAt = new Date().toISOString()
      await this.write(sessionId, target, deck)
      return { deck, previousVersion: previous?.version ?? 0 }
    })
  }

  /** Apply one UI or agent operation. */
  async mutate(sessionId, input = {}, session) {
    return this.locked(sessionId, async () => {
      const target = this.session(sessionId, session)
      const operation = input.operation !== null && typeof input.operation === 'object' ? input.operation : {}
      let previous = null
      try {
        previous = await this.read(sessionId, target)
      } catch (error) {
        if (operation.type !== 'new_deck' || error?.code !== 'corrupt-deck') throw error
        await this.quarantine(sessionId, target)
      }
      if (operation.type === 'new_deck') {
        const seed = operation.slide !== null && typeof operation.slide === 'object' && !Array.isArray(operation.slide)
          ? operation.slide
          : null
        const cover = normalizeSlide(seed === null
          ? { ...defaultSlide('cover'), title: String(operation.title ?? '').trim() || '未命名演示文稿' }
          : { ...seed, layout: 'cover' })
        const title = cover.title || String(operation.title ?? '').trim() || '未命名演示文稿'
        const fresh = blankDeck(title)
        if (THEME_IDS.includes(operation.theme)) fresh.theme = operation.theme
        fresh.title = title
        fresh.slides = [cover]
        fresh.id = `deck-${Date.now().toString(36)}`
        fresh.version = previous === null ? 1 : previous.version + 1
        fresh.createdAt = previous?.createdAt ?? new Date().toISOString()
        fresh.updatedAt = new Date().toISOString()
        await this.write(sessionId, target, fresh)
        return { deck: fresh, selected: 0, message: 'Created a new deck', previousVersion: previous?.version ?? 0 }
      }
      if (previous === null) {
        throw new DeckError('no-deck', 'This conversation has no presentation yet.', 404)
      }
      if (Number.isInteger(input.expectedVersion) && input.expectedVersion !== previous.version) {
        throw Object.assign(new DeckError('version-conflict', 'The presentation changed while you were editing. The latest version has been loaded.', 409), {
          currentVersion: previous.version,
        })
      }
      const result = applyOperation(previous, operation)
      const next = normalizeDeck(result.deck)
      next.version = previous.version + 1
      next.updatedAt = new Date().toISOString()
      next.exportPath = previous.exportPath
      next.exportedVersion = previous.exportedVersion
      await this.write(sessionId, target, next)
      return { deck: next, selected: result.selected, message: result.message, previousVersion: previous.version }
    })
  }

  /** Build and save the .pptx, then remember where it went. */
  async exportDeck(sessionId, options = {}, session) {
    return this.locked(sessionId, async () => {
      const target = this.session(sessionId, session)
      const deck = await this.read(sessionId, target)
      if (deck === null) throw new DeckError('no-deck', 'This conversation has no presentation yet.', 404)
      const cwd = this.exportCwd(target)
      const requested = typeof options.path === 'string' ? options.path.trim() : ''
      if (requested === '' && deck.exportPath !== '' && deck.exportedVersion === deck.version) {
        const existing = resolve(cwd, deck.exportPath)
        if (inside(cwd, existing) && existing !== cwd) {
          try {
            const info = await stat(existing)
            if (info.isFile()) {
              return {
                deck,
                fileName: basename(existing),
                relativePath: deck.exportPath,
                absolutePath: existing,
                bytes: info.size,
              }
            }
          } catch {
            // The file was removed by hand: rebuild it below.
          }
        }
      }
      let output
      if (requested === '') {
        output = resolve(cwd, `${safeFileName(deck.title)}.pptx`)
      } else {
        output = resolve(cwd, requested)
        if (!inside(cwd, output) || output === cwd) {
          throw new DeckError('path-outside-workspace', 'The export path must stay inside this conversation’s workspace.', 400)
        }
        if (extname(output).toLowerCase() !== '.pptx') output = `${output}.pptx`
      }
      if (!inside(cwd, output)) {
        throw new DeckError('path-outside-workspace', 'The export path must stay inside this conversation’s workspace.', 400)
      }
      await mkdir(dirname(output), { recursive: true })
      const bytes = await buildPptx(deck)
      await writeFile(output, bytes)
      const relativePath = relative(cwd, output).split(sep).join('/') || basename(output)
      const next = {
        ...deck,
        exportPath: relativePath,
        exportedVersion: deck.version,
      }
      await this.write(sessionId, target, next)
      return {
        deck: next,
        fileName: basename(output),
        relativePath,
        absolutePath: output,
        bytes: bytes.length,
      }
    })
  }

  /** Currently only used by the tool's create action. */
  async maybeExportAfterCreate(sessionId, session) {
    if (this.config.autoExportCreate === false) return null
    try {
      return await this.exportDeck(sessionId, {}, session)
    } catch {
      return null
    }
  }
}

export { summarizeDeck, slideAt }
