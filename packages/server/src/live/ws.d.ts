declare module 'ws' {
  import type { IncomingMessage } from 'node:http'
  import type { Duplex } from 'node:stream'
  class WebSocket {
    static readonly OPEN: 1
    readonly readyState: number
    constructor(address: string, options?: { readonly headers?: Readonly<Record<string, string>> })
    send(text: string): void
    ping(): void
    close(code?: number, reason?: string): void
    terminate(): void
    on(event: 'message', listener: (data: Buffer, isBinary: boolean) => void): void
    on(event: 'close' | 'open' | 'pong', listener: () => void): void
    on(event: 'error', listener: (error: Error) => void): void
  }
  class WebSocketServer {
    constructor(options: { readonly noServer: true; readonly maxPayload: number })
    handleUpgrade(request: IncomingMessage, socket: Duplex, head: Buffer, done: (socket: WebSocket) => void): void
    close(): void
  }
  export { WebSocket, WebSocketServer }
}
