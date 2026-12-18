import { createServer } from 'node:http'
import { getRequestListener } from '@hono/node-server'
import type { Hono } from 'hono'
import { WebSocketServer, type WebSocket } from 'ws'
import type { Rooms } from '../live/rooms.ts'
import { every } from './lifetime.ts'

const mostInOneMessage = 8 * 1024 * 1024, howOftenAsked = 20_000
export interface Listening { readonly port: number; readonly close: () => Promise<void> }
export interface Where { readonly port: number; readonly host?: string }

export async function listenOn(app: Hono, rooms: Rooms, isKnown: (origin: string) => boolean, { port, host = '127.0.0.1' }: Where): Promise<Listening> {
  const answer = getRequestListener(app.fetch), server = createServer({ requestTimeout: 120_000, headersTimeout: 20_000, maxHeaderSize: 32 * 1024 }, (incoming, outgoing) => { answer(incoming, outgoing).catch((error: unknown) => { const { report } = rooms.world; report(error) }) }), sockets = new WebSocketServer({ noServer: true, maxPayload: mostInOneMessage }), open = new Map<WebSocket, boolean>()
  server.on('upgrade', (request, socket, head) => {
    const { origin } = request.headers
    if (request.url?.split('?')[0] !== '/live' || (origin !== undefined && !isKnown(origin)) || open.size >= 10_000) { socket.end('HTTP/1.1 403 Forbidden\r\nConnection: close\r\n\r\n'); return }
    sockets.handleUpgrade(request, socket, head, (line) => {
      const connection = rooms.connect({ send: (text) => { if (line.readyState === 1) line.send(text) }, close: () => { line.close() } })
      open.set(line, true)
      line.on('pong', () => { open.set(line, true) })
      line.on('message', (data, isBinary) => { if (isBinary) connection.end(); else connection.said(data.toString('utf8')) })
      line.on('close', () => { open.delete(line); connection.end() })
      line.on('error', (error) => { const { report } = rooms.world; report(error) })
    })
  })
  const stop = every(howOftenAsked, () => { for (const [line, answered] of open) { if (answered) { open.set(line, false); line.ping() } else line.terminate() } })
  await new Promise<void>((resolve, reject) => { server.once('error', reject); server.listen(port, host, () => { server.off('error', reject); resolve() }) })
  const at = server.address()
  return {
    port: typeof at === 'object' && at !== null ? at.port : port,
    close: async () => {
      stop()
      for (const line of open.keys()) line.terminate()
      sockets.close()
      await new Promise<void>((done) => { server.close(() => { done() }); server.closeAllConnections() })
    },
  }
}
