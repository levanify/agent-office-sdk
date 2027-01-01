import { Buffer } from 'node:buffer'
import type { Socket } from 'node:net'
import { deserialize, serialize } from 'node:v8'
import { wrongMessage } from './worker-messages.ts'

const limit = 512 * 1024 * 1024

export function send(socket: Socket, value: object): void {
  const bytes = serialize(value)
  if (bytes.length > limit) {
    socket.destroy()
    return
  }
  const header = Buffer.alloc(4)
  header.writeUInt32BE(bytes.length)
  socket.write(header)
  socket.write(bytes)
}

const report = (why: string): void => {
  process.stderr.write(`${why}\n`)
}
export function turnAway(socket: Socket): void {
  report(wrongMessage)
  socket.destroy()
}

export function receive(socket: Socket, accept: (value: unknown) => void): void {
  let header = true,
    buffer = Buffer.alloc(4),
    at = 0
  socket.on('error', () => {
    socket.destroy()
  })
  socket.on('data', (chunk: Buffer) => {
    try {
      for (let offset = 0; offset < chunk.length && !socket.destroyed;) {
        const amount = Math.min(buffer.length - at, chunk.length - offset)
        chunk.copy(buffer, at, offset, offset + amount)
        at += amount
        offset += amount
        if (at < buffer.length) continue
        if (header) {
          const size = buffer.readUInt32BE()
          if (size === 0 || size > limit) {
            socket.destroy()
            return
          }
          buffer = Buffer.alloc(size)
        } else {
          accept(deserialize(buffer))
          buffer = Buffer.alloc(4)
        }
        header = !header
        at = 0
      }
    } catch {
      report('Worker channel could not decode a message')
      socket.destroy()
    }
  })
}
