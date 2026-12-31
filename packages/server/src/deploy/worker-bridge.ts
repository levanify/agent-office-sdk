import { createConnection } from 'node:net'
import { Result, Schema } from 'effect'
import { taking, readAs } from '@office/core'
import { greeting, receive, request, response, send } from './worker-channel.ts'

const location = taking({ socket: Schema.String.check(Schema.isStartingWith('/')) })
const exhausted = taking({ kind: Schema.Literal('memory') })

process.once('disconnect', () => {
  process.exit(0)
})
process.once('message', (input: unknown) => {
  const socket = createConnection(Schema.decodeUnknownSync(location)(input).socket)
  let phase: 'opening' | 'waiting' | 'working' = 'opening'
  socket.on('close', () => {
    process.exit(79)
  })
  receive(socket, (value) => {
    if (Result.isSuccess(readAs(exhausted, value))) process.exit(78)
    if (phase === 'waiting' || process.send === undefined) {
      socket.destroy()
      return
    }
    const event =
      phase === 'opening' ? Schema.decodeUnknownSync(greeting)(value) : Schema.decodeUnknownSync(response)(value)
    phase = 'waiting'
    process.send(event)
  })
  process.on('message', (value: unknown) => {
    if (phase !== 'waiting') {
      socket.destroy()
      return
    }
    phase = 'working'
    send(socket, Schema.decodeUnknownSync(request)(value))
  })
})
