import { Buffer } from 'node:buffer'
import { connect, createServer } from 'node:net'
import { z } from 'zod'

const Statement = z.object({ 'Query Text': z.string(), Plan: z.unknown() })
const Node = z.object({
  'Node Type': z.string(),
  'Relation Name': z.string().optional(),
  'Index Name': z.string().optional(),
  'Function Name': z.string().optional(),
  'CTE Name': z.string().optional(),
  'Parent Relationship': z.string().optional(),
  'Actual Rows': z.number().default(0),
  'Actual Loops': z.number().default(0),
  'Rows Removed by Filter': z.number().default(0),
  'Rows Removed by Join Filter': z.number().default(0),
  'Rows Removed by Index Recheck': z.number().default(0),
  Plans: z.array(z.unknown()).default([]),
})
export interface Step {
  readonly does: string
  readonly times: number
  readonly rows: number
}
export interface Asked {
  readonly text: string
  readonly steps: readonly Step[]
}
const stepsOf = (plan: unknown): readonly Step[] => {
  const its = Node.parse(plan),
    times = its['Actual Loops'],
    each =
      its['Actual Rows'] +
      its['Rows Removed by Filter'] +
      its['Rows Removed by Join Filter'] +
      its['Rows Removed by Index Recheck']
  return [
    {
      does: [its['Node Type'], its['Relation Name'], its['Index Name'], its['Function Name'], its['CTE Name']]
        .filter((name) => name !== undefined)
        .join(' '),
      times,
      rows: Math.round(each * times),
    },
    ...its.Plans.flatMap(stepsOf),
  ]
}
const messageIn = (body: Buffer): string | undefined =>
  body
    .toString('utf8')
    .split('\0')
    .find((field) => field.startsWith('M'))
    ?.slice(1)
function* messagesOf(
  bytes: Buffer,
): Generator<{ readonly kind: string; readonly body: Buffer; readonly ends: number }> {
  for (let at = 0; at + 5 <= bytes.length;) {
    const ends = at + 1 + bytes.readUInt32BE(at + 1)
    if (ends > bytes.length) return
    yield { kind: String.fromCharCode(bytes[at] ?? 0), body: bytes.subarray(at + 5, ends), ends }
    at = ends
  }
}
export const tellsItsWork = (name: string): readonly string[] =>
  [
    "session_preload_libraries = 'auto_explain'",
    'auto_explain.log_min_duration = 0',
    'auto_explain.log_analyze = on',
    'auto_explain.log_timing = off',
    'auto_explain.log_nested_statements = on',
    "auto_explain.log_format = 'json'",
    "auto_explain.log_level = 'notice'",
    'plan_cache_mode = force_custom_plan',
    'jit = off',
    'enable_seqscan = off',
  ].map((setting) => `alter database ${name} set ${setting}`)

export interface WatchedWire {
  readonly owner: string
  readonly during: <T>(work: () => Promise<T>) => Promise<{ readonly gave: T; readonly asked: readonly Asked[] }>
  readonly close: () => Promise<void>
}
export async function watchedWire(owner: string): Promise<WatchedWire> {
  const to = new URL(owner),
    heard = new Set<Asked>()
  const server = createServer((near) => {
    const far = connect(Number(to.port), to.hostname),
      kept = { bytes: Buffer.alloc(0), asksForPeople: false },
      end = (): void => {
        near.destroy()
        far.destroy()
      }
    for (const socket of [near, far]) {
      socket.on('error', end)
      socket.on('close', end)
    }
    near.once('data', (hello) => {
      kept.asksForPeople = hello.includes('user\0office_app\0')
    })
    near.pipe(far)
    far.on('data', (data: Buffer) => {
      const all = Buffer.concat([kept.bytes, data])
      let read = 0
      for (const { kind, body, ends } of messagesOf(all)) {
        const plan =
          kind === 'N' && kept.asksForPeople ? /plan:\s*(\{[^]*\})/.exec(messageIn(body) ?? '')?.[1] : undefined
        if (plan !== undefined) {
          const { 'Query Text': text, Plan } = Statement.parse(JSON.parse(plan))
          heard.add({ text: text.replace(/\s+/g, ' '), steps: stepsOf(Plan) })
        }
        read = ends
      }
      kept.bytes = all.subarray(read)
      near.write(data)
    })
  })
  await new Promise<void>((done) => {
    server.listen(0, '127.0.0.1', done)
  })
  const { port } = z.object({ port: z.number() }).parse(server.address()),
    through = new URL(owner)
  through.hostname = '127.0.0.1'
  through.port = String(port)
  return {
    owner: through.toString(),
    during: async (work) => {
      heard.clear()
      const gave = await work(),
        asked = [...heard]
      heard.clear()
      return { gave, asked }
    },
    close: () =>
      new Promise((done) => {
        server.close(() => {
          done()
        })
      }),
  }
}
