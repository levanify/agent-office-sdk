import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { pdfiumFile } from './pdf-reading.ts'
import type { EngineChoice } from './rust-engine.ts'
import { fork } from 'node:child_process'
import { createServer, type Server } from 'node:net'
import { workerRuntime } from './worker-runtime.ts'
import { greeting, receive, request, response, send } from './worker-channel.ts'

export function workerService(kills: () => number, megabytes: number, rustEngine?: EngineChoice): Server {
  let occupied = false
  return createServer((socket) => {
    if (occupied) {
      socket.destroy()
      return
    }
    occupied = true
    const before = kills()
    const child = fork(new URL('./worker-process.ts', import.meta.url), [], workerRuntime(megabytes))
    let phase: 'opening' | 'waiting' | 'working' = 'opening'
    child.on('error', () => {
      socket.destroy()
    })
    child.once('close', (code, signal) => {
      occupied = false
      if (socket.destroyed) return
      if (code === 78 || (signal === 'SIGKILL' && kills() > before)) send(socket, { kind: 'memory' })
      socket.end()
    })
    socket.once('close', () => {
      if (child.exitCode === null && child.signalCode === null) child.kill('SIGKILL')
    })
    receive(socket, (value) => {
      if (phase !== 'waiting') {
        socket.destroy()
        return
      }
      phase = 'working'
      child.send(Schema.decodeUnknownSync(request)(value))
    })
    child.on('message', (value: unknown) => {
      if (phase === 'waiting' || socket.destroyed) {
        socket.destroy()
        return
      }
      const result = readAs(phase === 'opening' ? greeting : response, value)
      if (Result.isFailure(result)) {
        socket.destroy()
        return
      }
      phase = 'waiting'
      send(socket, result.success)
    })
    child.send({
      entry: new URL('./file-worker.ts', import.meta.url).href,
      gives: {
        fontFolder: new URL('../../../draw/fonts/', import.meta.url).href,
        pdfiumFile: pdfiumFile(),
        ...(rustEngine === undefined ? {} : { rustEngine }),
      },
      megabytes,
    })
  })
}
