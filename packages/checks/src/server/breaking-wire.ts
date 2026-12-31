import type { Buffer } from 'node:buffer'
import { connect, createServer, type Socket } from 'node:net'

export interface BreakingWire {
  readonly owner: string
  readonly breaks: () => number
  readonly mend: () => void
  readonly close: () => Promise<void>
}
export function seeded(seed: number): () => number {
  const state = { now: seed >>> 0 }
  return () => {
    state.now = (state.now + 0x6d2b79f5) >>> 0
    const a = Math.imul(state.now ^ (state.now >>> 15), state.now | 1),
      b = a ^ (a + Math.imul(a ^ (a >>> 7), a | 61))
    return ((b ^ (b >>> 14)) >>> 0) / 4_294_967_296
  }
}
export type Part = 'goes' | 'is cut' | 'goes, and nothing comes back'
interface Watched {
  readonly said: (data: Buffer) => Part
}
async function wire(
  owner: string,
  watches: () => Watched,
  cut: () => void,
): Promise<{ readonly owner: string; readonly close: () => Promise<void> }> {
  const to = new URL(owner),
    open = new Set<Socket>()
  const server = createServer((near) => {
    const far = connect(Number(to.port), to.hostname),
      { said } = watches(),
      state = { waits: false },
      both = [near, far],
      end = (): void => {
        for (const socket of both) socket.destroy()
      }
    const cuts = (): void => {
      if (!near.destroyed) cut()
      end()
    }
    for (const socket of both) {
      open.add(socket)
      socket.on('error', end)
      socket.on('close', () => {
        open.delete(socket)
        end()
      })
    }
    near.on('data', (data: Buffer) => {
      const part = said(data)
      if (part === 'is cut') {
        cuts()
        return
      }
      state.waits = part !== 'goes'
      far.write(data)
    })
    far.on('data', (data) => {
      if (state.waits) cuts()
      else near.write(data)
    })
  })
  await new Promise<void>((done) => {
    server.listen(0, '127.0.0.1', done)
  })
  const at = server.address(),
    through = new URL(owner)
  if (typeof at !== 'object' || at === null) throw new Error('The wire has no port')
  through.hostname = '127.0.0.1'
  through.port = String(at.port)
  return {
    owner: through.toString(),
    close: async () => {
      for (const socket of open) socket.destroy()
      await new Promise<void>((done) => {
        server.close(() => {
          done()
        })
      })
    },
  }
}
export async function breakingWire(owner: string, seed: number, atMostAfter: number): Promise<BreakingWire> {
  const next = seeded(seed),
    counted = { breaks: 0, mended: false }
  const its = await wire(
    owner,
    () => {
      const after = 1 + Math.floor(next() * atMostAfter),
        last = next() < 0.5 ? 'goes, and nothing comes back' : 'is cut',
        state = { sent: 0 }
      return { said: () => (!counted.mended && ++state.sent >= after ? last : 'goes') }
    },
    () => {
      counted.breaks++
    },
  )
  return {
    ...its,
    breaks: () => counted.breaks,
    mend: () => {
      counted.mended = true
    },
  }
}
export async function losesTheAnswerTo(owner: string, statement: string): Promise<BreakingWire> {
  const counted = { breaks: 0, mended: false }
  const its = await wire(
    owner,
    () => {
      const state = { isIt: false }
      return {
        said: (data) => {
          state.isIt ||= data.includes(statement)
          return state.isIt && !counted.mended && data.includes('commit') ? 'goes, and nothing comes back' : 'goes'
        },
      }
    },
    () => {
      counted.breaks++
      counted.mended = true
    },
  )
  return {
    ...its,
    breaks: () => counted.breaks,
    mend: () => {
      counted.mended = true
    },
  }
}
export async function stopsAfter(
  owner: string,
  sent: number,
  last: Part = 'is cut',
): Promise<BreakingWire & { readonly sent: () => number }> {
  const counted = { sent: 0, breaks: 0, mended: false }
  const its = await wire(
    owner,
    () => ({ said: () => (!counted.mended && ++counted.sent > sent ? last : 'goes') }),
    () => {
      counted.breaks++
    },
  )
  return {
    ...its,
    sent: () => counted.sent,
    breaks: () => counted.breaks,
    mend: () => {
      counted.mended = true
    },
  }
}
