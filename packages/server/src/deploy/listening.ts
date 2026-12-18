import { createServer } from 'node:http'
import { getRequestListener } from '@hono/node-server'
import type { Hono } from 'hono'
import { WebSocketServer, type WebSocket } from 'ws'
import { limits } from '../access/limits.data.ts'
import type { Rooms } from '../live/rooms.ts'
import { every } from './lifetime.ts'

const howOftenAsked = 20_000
export interface Listening { readonly port: number; readonly close: () => Promise<void> }
export interface Where { readonly port: number; readonly host?: string; readonly addressHeader?: string | undefined }

export async function listenOn(app: Hono, rooms: Rooms, isKnown: (origin: string) => boolean, { port, host = '127.0.0.1', addressHeader }: Where): Promise<Listening> {
  const answer = getRequestListener(app.fetch), server = createServer({ requestTimeout: limits.seconds.forOneRequest * 1_000, headersTimeout: limits.seconds.forTheHeaders * 1_000, maxHeaderSize: 32 * 1024 }, (incoming, outgoing) => { answer(incoming, outgoing).catch((error: unknown) => { const { report } = rooms.world; report(error) }) }), sockets = new WebSocketServer({ noServer: true, maxPayload: limits.bytes.message }), open = new Map<WebSocket, boolean>()
  server.on('upgrade', (request, socket, head) => {
    const { origin } = request.headers, said = addressHeader === undefined ? undefined : request.headers[addressHeader.toLowerCase()], from = typeof said === 'string' ? said.split(',').at(-1)?.trim() ?? '' : request.socket.remoteAddress ?? ''
    if (request.url?.split('?')[0] !== '/live' || (origin !== undefined && !isKnown(origin)) || open.size >= limits.atOnce.lines || rooms.silentFrom(from) >= limits.atOnce.silentLinesFromOneAddress) { socket.end('HTTP/1.1 403 Forbidden\r\nConnection: close\r\n\r\n'); return }
    sockets.handleUpgrade(request, socket, head, (line) => {
      const connection = rooms.connect({ send: (text) => { if (line.readyState === 1) line.send(text) }, close: () => { line.close() } }, from)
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
