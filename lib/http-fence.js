/**
 * Request admission for this plugin's exact routes.
 *
 * Exact registrations skip the shipped /api fence, so each route checks the
 * Host header against loopback and rejects a foreign Origin. This mirrors the
 * shipped local plugins; it is not authentication by itself (the route still
 * runs behind the WebServer's required-peer admission).
 */

/** @returns one header value, case-insensitively. */
export function headerOf(request, name) {
  const headers = request?.headers
  if (headers === undefined || headers === null) return undefined
  const value = typeof headers.get === 'function' ? headers.get(name) : headers[name.toLowerCase()]
  if (Array.isArray(value)) return value[0]
  return typeof value === 'string' ? value : undefined
}

export function isLoopbackAuthority(host) {
  if (typeof host !== 'string' || host === '') return false
  const lower = host.toLowerCase()
  const name = lower.startsWith('[') ? lower.slice(0, lower.indexOf(']') + 1) : lower.split(':')[0]
  return name === '127.0.0.1' || name === 'localhost' || name === '[::1]' || name === '::ffff:127.0.0.1'
}

export function sameOrigin(origin, host) {
  if (typeof origin !== 'string' || origin === '' || typeof host !== 'string' || host === '') return false
  try {
    return new URL(origin).host.toLowerCase() === host.toLowerCase()
  } catch {
    return false
  }
}

/** @returns an admission verdict for the request authority. */
export function authorityVerdict(request) {
  const host = headerOf(request, 'host')
  if (!isLoopbackAuthority(host)) {
    return { ok: false, status: 403, code: 'untrusted-origin', message: 'The request Host is not loopback.' }
  }
  const origin = headerOf(request, 'origin')
  if (origin !== undefined && !sameOrigin(origin, host)) {
    return { ok: false, status: 403, code: 'untrusted-origin', message: 'The request Origin does not match its Host.' }
  }
  return { ok: true }
}

/** Read a size-capped JSON object body. */
export async function readJsonBody(request, maxBytes = 256 * 1024) {
  const chunks = []
  let size = 0
  try {
    for await (const chunk of request) {
      const bytes = Buffer.isBuffer(chunk) ? chunk : Buffer.from(String(chunk))
      size += bytes.length
      if (size > maxBytes) {
        return { ok: false, status: 413, code: 'too-large', message: `The request body exceeds ${maxBytes} bytes.` }
      }
      chunks.push(bytes)
    }
  } catch {
    return { ok: false, status: 400, code: 'bad-request', message: 'Could not read the request body.' }
  }
  if (size === 0) return { ok: false, status: 400, code: 'bad-request', message: 'The request body is empty.' }
  let value
  try {
    value = JSON.parse(Buffer.concat(chunks).toString('utf8'))
  } catch {
    return { ok: false, status: 400, code: 'bad-request', message: 'The request body is not valid JSON.' }
  }
  if (value === null || typeof value !== 'object' || Array.isArray(value)) {
    return { ok: false, status: 400, code: 'bad-request', message: 'The request body must be a JSON object.' }
  }
  return { ok: true, value }
}
