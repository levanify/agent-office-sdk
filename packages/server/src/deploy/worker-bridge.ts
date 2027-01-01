import { createConnection } from 'node:net'
import { receive, send, turnAway } from './worker-channel.ts'
import { memoryIsFull, requestIn, responseIn, socketIn, wrongMessage } from './worker-messages.ts'

process.once('disconnect', () => {
  process.exit(0)
})
process.once('message', (input: unknown) => {
  const path = socketIn(input)
  if (path === undefined) throw new Error(wrongMessage)
  const socket = createConnection(path)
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
    if (event === undefined) turnAway(socket)
    else process.send(event)
  })
  process.on('message', (value: unknown) => {
    if (phase !== 'waiting') {
      socket.destroy()
      return
    }
    phase = 'working'
    const asked = requestIn(value)
    if (asked === undefined) throw new Error(wrongMessage)
    send(socket, asked)
  })
})
