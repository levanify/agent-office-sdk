import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles, sheetWith, type Files } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { agentOf, company, good, idIn, type Caller, type Company } from './test-office.ts'

const many = Array.from({ length: 520 }, (_, i) => i)
async function eightAtOnce<T>(all: readonly T[], run: (one: T) => Promise<unknown>): Promise<void> {
  const left = [...all]
  await Promise.all(
    Array.from({ length: 8 }, async () => {
      for (let one = left.pop(); one !== undefined; one = left.pop()) await run(one)
    }),
  )
}

describe('one organisation cannot use up what belongs to all', () => {
  let files: Files, other: Company
  const calls = async (who: Caller): Promise<Caller> => overHttp(await agentOf(who), files.origin).caller
  beforeAll(async () => {
    files = await openFiles()
    other = await company(files.office, 'other')
  }, 120_000)
  afterAll(() => files.close())

  it('P03 T06 leaves room for private outlines of another organisation [cap:ACTION-SESSION]', async () => {
    const makes = async (who: Caller, into: string): Promise<string> =>
      idIn(await who.do('create', { type: 'document', title: 'Private', in: into }))
    const starts = (who: Caller, id: string): Promise<unknown> =>
      who.send('session', {
        id,
        changeId: who.changeId(),
        command: { action: 'document.collapse', step: 'start', revision: 0 },
      })
    const greedy: Caller[] = [],
      theirs: string[] = [],
      answers: unknown[] = []
    for (let i = 0; i < 10; i++) greedy.push(await calls(files.boss))
    for (let i = 0; i < 52; i++) theirs.push(await makes(files.boss, files.acme.shared))
    await eightAtOnce(
      greedy.flatMap((who) => theirs.map((id) => ({ who, id }))),
      async ({ who, id }) => answers.push(await starts(who, id)),
    )
    expect(answers).toContainEqual(expect.objectContaining({ refused: 'again' }))
    expect(await starts(await calls(files.mia), await makes(files.mia, files.acme.shared))).toMatchObject({
      status: 'active',
    })
    expect(await starts(await calls(other.boss), await makes(other.boss, other.shared))).toMatchObject({
      status: 'active',
    })
  }, 300_000)

  it('P03 T06 keeps the place in a long read of another organisation [cap:ACTION-FETCH]', async () => {
    const rows = Array.from({ length: 6 }, (_, i) => [`Row ${i}`])
    const pageOf = async (who: Caller, id: string, after?: string): Promise<string> => {
      const page = { what: 'object', place: 'Sheet1!A1:A6', limit: 2, ...(after === undefined ? {} : { after }) }
      return Schema.decodeUnknownSync(Schema.String)(good(await who.send('fetch', { id, ...page }))['next'])
    }
    const mine = await sheetWith(other.boss, 'Mine', rows, other.shared),
      theirs = await sheetWith(files.boss, 'Theirs', rows, files.acme.shared)
    const reader = await calls(other.boss),
      greedy = await calls(files.mia)
    const next = await pageOf(reader, mine)
    await eightAtOnce(many, () => pageOf(greedy, theirs))
    expect(await pageOf(reader, mine, next)).toMatch(/^trace_/)
  }, 300_000)
})
