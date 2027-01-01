import { createConnection } from 'node:net'
import { receive, send } from './worker-channel.ts'
import { memoryIsFull, requestIn, responseIn, socketIn } from './worker-messages.ts'

process.once('disconnect', () => {
  process.exit(0)
})
process.once('message', (input: unknown) => {
  const socket = createConnection(socketIn(input))
  let phase: 'opening' | 'waiting' | 'working' = 'opening'
  socket.on('close', () => {
    process.exit(79)
  })
  receive(socket, (value) => {
    if (memoryIsFull(value)) process.exit(78)
    if (phase === 'waiting' || process.send === undefined) {
      socket.destroy()
      return
    }
    const event = responseIn(value, phase)
    phase = 'waiting'
    process.send(event)
  })
  process.on('message', (value: unknown) => {
    if (phase !== 'waiting') {
      socket.destroy()
      return
    }
    phase = 'working'
    send(socket, requestIn(value))
  })
})
