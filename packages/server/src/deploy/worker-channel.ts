import { Buffer } from 'node:buffer'
import type { Socket } from 'node:net'
import { deserialize, serialize } from 'node:v8'
import { Schema } from 'effect'
import { oneBy, taking, giving } from '@office/core'
import type { TaskName } from '../artifacts/workbench.ts'

const tasks: Readonly<Record<TaskName, true>> = {
  begin: true,
  pdfFiles: true,
  mergeFiles: true,
  save: true,
  send: true,
  read: true,
  compare: true,
  compareFiles: true,
  links: true,
  cites: true,
  cellHistory: true,
  whoWrote: true,
  entries: true,
  marks: true,
  write: true,
  pdf: true,
  picture: true,
  view: true,
  calculate: true,
  goBack: true,
  comeBack: true,
  cut: true,
  signatures: true,
  countPages: true,
  password: true,
}
export const request = taking({
  name: Schema.String.check(Schema.makeFilter((key) => Object.hasOwn(tasks, key))),
  takes: giving({}),
  pdfPages: Schema.optional(Schema.Literal(true)),
})
const reports = Schema.Array(Schema.String)
export const response = oneBy('kind', [
  taking({ kind: Schema.Literal('made'), reports, made: Schema.Unknown }),
  taking({ kind: Schema.Literal('failed'), reports }),
  taking({ kind: Schema.Literal('refused'), reports, refused: Schema.String, message: Schema.String }),
])
export const greeting = taking({ kind: Schema.Literal('ready') })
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

function report(error: unknown): void {
  process.stderr.write(
    Schema.isSchemaError(error) ? 'Invalid worker message shape\n' : 'Worker channel could not decode a message\n',
  )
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
    } catch (error) {
      report(error)
      socket.destroy()
    }
  })
}
