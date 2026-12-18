import { mkdirSync } from 'node:fs'
import { Server } from 'node:net'
import { join } from 'node:path'

const [first = 0, count = 0] = (process.env.CLOSED_DOORS ?? '').split('+').map(Number), folder = process.env.CLOSED_DOORS_TAKEN ?? ''
const mine = { next: Math.floor(Math.random() * count) }
function free() {
  for (let tries = 0; tries < count; tries++) {
    const port = first + mine.next++ % count
    try { mkdirSync(join(folder, String(port))); return port } catch (error) { if (error.code !== 'EEXIST') throw error }
  }
  throw new Error(`All ${count} doors of this closed place were used`)
}
const listen = Server.prototype.listen
Server.prototype.listen = function listenInside(...args) {
  const [where] = args
  if (typeof where === 'object' && where !== null && where.path === undefined && !where.port) return listen.call(this, { ...where, port: free() }, ...args.slice(1))
  if (where === 0 || where === undefined || typeof where === 'function') return listen.call(this, free(), ...(where === 0 ? args.slice(1) : args))
  return listen.apply(this, args)
}
