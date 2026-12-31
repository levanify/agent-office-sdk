import { connectionHeader } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import { noAnswer, offline } from './failure.ts'

export interface Asked {
  readonly method: 'GET' | 'POST' | 'PUT' | 'DELETE'
  readonly path: string
  readonly body?: string | Uint8Array
  readonly type?: string
  readonly connection?: string | undefined
}
export interface Answered {
  readonly status: number
  readonly header: (name: string) => string | undefined
  readonly text: () => Promise<string>
  readonly bytes: () => Promise<Uint8Array>
}
export interface Heard {
  readonly opened: () => void
  readonly said: (text: string) => void
  readonly ended: () => void
}
export interface Line {
  readonly send: (text: string) => void
  readonly close: () => void
}
export interface Door {
  readonly ask: (asked: Asked) => Promise<Answered>
  readonly dial: (path: string, heard: Heard) => Line
  readonly whenBack: (go: () => void) => () => void
}

const longest = 120_000

export function webDoor(server: string, token: () => string | undefined, browserSession: boolean): Door {
  const base = new URL(server, window.location.href).href.replace(/\/$/, '')
  return {
    ask: async ({ method, path, body, connection, type = 'application/json' }) => {
      const whole = /^https?:/.test(path) ? path : `${base}${path}`,
        authenticated =
          new URL(whole).origin === new URL(base).origin && !(method === 'GET' && path === '/v1/description'),
        key = authenticated ? token() : undefined
      const { answer, bytes } = await fetch(whole, {
        method,
        credentials: authenticated && browserSession && key === undefined ? 'include' : 'omit',
        signal: AbortSignal.timeout(longest),
        headers: {
          ...(key === undefined ? {} : { authorization: `Bearer ${key}` }),
          ...(body === undefined ? {} : { 'content-type': type }),
          ...(connection === undefined || !authenticated ? {} : { [connectionHeader]: connection }),
        },
        ...(body === undefined ? {} : { body: typeof body === 'string' ? body : new Uint8Array(body) }),
      })
        .then(async (answer) => ({ answer, bytes: new Uint8Array(await answer.arrayBuffer()) }))
        .catch((error: unknown) => {
          throw error instanceof DOMException && error.name === 'TimeoutError' ? noAnswer() : offline()
        })
      return {
        status: answer.status,
        header: (name) => answer.headers.get(name) ?? undefined,
        text: () => Promise.resolve(new TextDecoder().decode(bytes)),
        bytes: () => Promise.resolve(bytes),
      }
    },
    dial: (path, heard) => {
      const life = new Lifetime(),
        socket = new WebSocket(`${base.replace(/^http/, 'ws')}${path}`)
      const end = (): void => {
        if (!life.open) return
        life.close()
        heard.ended()
      }
      life.until(() => {
        socket.close()
      })
      life.listen<WebSocketEventMap, 'open'>(socket, 'open', heard.opened)
      life.listen<WebSocketEventMap, 'message'>(socket, 'message', (event) => {
        if (typeof event.data === 'string') heard.said(event.data)
      })
      life.listen<WebSocketEventMap, 'close'>(socket, 'close', end)
      life.listen<WebSocketEventMap, 'error'>(socket, 'error', end)
      return {
        send: (text) => {
          if (socket.readyState === WebSocket.OPEN) socket.send(text)
        },
        close: life.close,
      }
    },
    whenBack: (go) => {
      const life = new Lifetime()
      life.listen<WindowEventMap, 'online'>(window, 'online', go)
      life.listen<DocumentEventMap, 'visibilitychange'>(document, 'visibilitychange', () => {
        if (document.visibilityState === 'visible') go()
      })
      return life.close
    },
  }
}
