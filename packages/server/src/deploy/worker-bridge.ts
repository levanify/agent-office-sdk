import { createConnection } from 'node:net'
import { z } from 'zod'
import { greeting, receive, request, response, send } from './worker-channel.ts'

const location = z.strictObject({ socket: z.string().startsWith('/') })
const exhausted = z.strictObject({ kind: z.literal('memory') })

process.once('disconnect', () => { process.exit(0) })
process.once('message', (input: unknown) => {
  const socket = createConnection(location.parse(input).socket)
  let phase: 'opening' | 'waiting' | 'working' = 'opening'
  socket.on('close', () => { process.exit(79) })
  receive(socket, (value) => {
    if (exhausted.safeParse(value).success) process.exit(78)
    if (phase === 'waiting' || process.send === undefined) { socket.destroy(); return }
    const event = phase === 'opening' ? greeting.parse(value) : response.parse(value)
    phase = 'waiting'
    process.send(event)
  })
  process.on('message', (value: unknown) => {
    if (phase !== 'waiting') { socket.destroy(); return }
    phase = 'working'
    send(socket, request.parse(value))
  })
})
