import { once } from 'node:events'
import { Schema } from 'effect'
import { createServer } from '@office/server'
import { notes } from './notes-served.ts'
import { founded, somePeople } from './test-office.ts'

const Wish = Schema.Struct({
  owner: Schema.String,
  password: Schema.String,
  files: Schema.String,
  server: Schema.String,
  leaseSeconds: Schema.Finite,
})
const [said] = Schema.decodeUnknownSync(Schema.Array(Schema.Unknown))(await once(process, 'message')),
  { owner, password, ...wish } = Schema.decodeUnknownSync(Wish)(said)
const people = somePeople()
founded(people, 'acme')
const office = createServer({
  ...wish,
  people,
  database: { owner, password },
  origin: 'http://localhost:4100',
  types: [notes],
  report: (error) => {
    process.stderr.write(`${wish.server}: ${String(error)}\n`)
  },
})
process.send?.((await office.listen({ port: 0 })).port)
await Promise.race([once(process, 'message'), once(process, 'disconnect')])
await office.close()
if (process.connected) process.disconnect?.()
