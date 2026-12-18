import { connect, createServer, type Socket } from 'node:net'

export interface BreakingWire { readonly owner: string; readonly breaks: () => number; readonly mend: () => void; readonly close: () => Promise<void> }
export function seeded(seed: number): () => number {
  const state = { now: seed >>> 0 }
  return () => {
    state.now = (state.now + 0x6d2b79f5) >>> 0
    const a = Math.imul(state.now ^ (state.now >>> 15), state.now | 1), b = a ^ (a + Math.imul(a ^ (a >>> 7), a | 61))
    return ((b ^ (b >>> 14)) >>> 0) / 4_294_967_296
  }
}
export async function breakingWire(owner: string, seed: number, atMostAfter: number): Promise<BreakingWire> {
  const to = new URL(owner), next = seeded(seed), counted = { breaks: 0, mended: false }, open = new Set<Socket>()
  const server = createServer((near) => {
    const far = connect(Number(to.port), to.hostname), after = 1 + Math.floor(next() * atMostAfter), losesAnswer = next() < 0.5, state = { sent: 0, waits: false }
    const cut = (): void => { if (!near.destroyed) counted.breaks++; near.destroy(); far.destroy() }
    for (const socket of [near, far]) { open.add(socket); socket.on('error', () => { near.destroy(); far.destroy() }); socket.on('close', () => { open.delete(socket); near.destroy(); far.destroy() }) }
    near.on('data', (data) => {
      const isLast = !counted.mended && ++state.sent >= after
      if (isLast && !losesAnswer) { cut(); return }
      state.waits = isLast
      far.write(data)
    })
    far.on('data', (data) => { if (state.waits) cut(); else near.write(data) })
  })
  await new Promise<void>((done) => { server.listen(0, '127.0.0.1', done) })
  const at = server.address(), through = new URL(owner)
  if (typeof at !== 'object' || at === null) throw new Error('The wire has no port')
  through.hostname = '127.0.0.1'
  through.port = String(at.port)
  return {
    owner: through.toString(), breaks: () => counted.breaks, mend: () => { counted.mended = true },
    close: async () => { for (const socket of open) socket.destroy(); await new Promise<void>((done) => { server.close(() => { done() }) }) },
  }
}
