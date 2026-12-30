import { once } from 'node:events'
import { z } from 'zod'
import { createServer } from '@office/server'
import { notes } from './notes-served.ts'
import { founded, somePeople } from './test-office.ts'

const Wish = z.object({
  owner: z.string(),
  password: z.string(),
  files: z.string(),
  server: z.string(),
  leaseSeconds: z.number(),
})
const [said] = z.array(z.unknown()).parse(await once(process, 'message')),
  { owner, password, ...wish } = Wish.parse(said)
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
