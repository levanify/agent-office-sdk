import { afterEach, beforeEach, expect, it } from 'vitest'
import { Schema } from 'effect'
import { isRefusal, type Refusal } from '@office/core'
import type { Office, Reply } from '@office/server'
import { changing, goesLive, puts } from './live-person.ts'
import {
  agentOf,
  company,
  idIn,
  listIn,
  makePlace,
  openOffice,
  toldOf,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const rounds = 12
let place: Place, office: Office, acme: Company, other: Company, faults: string[]
beforeEach(async () => {
  faults = []
  place = await makePlace()
  office = openOffice(place, {
    memoryForFiles: { budget: 3_000_000, ceiling: 1e9, used: () => 0, pause: () => Promise.resolve() },
    report: (error) => {
      faults.push(toldOf(error))
    },
  })
  acme = await company(office, 'acme')
  other = await company(office, 'other')
}, 60_000)
afterEach(async () => {
  await office.close()
  await place.drop()
})
async function done(go: () => Promise<Reply | Refusal>): Promise<Reply> {
  for (let i = 0; i < 200; i++) {
    const answer = await go()
    if (!isRefusal(answer)) return answer
    if (answer.refused !== 'again') throw new Error(`${answer.refused}: ${answer.message}`)
  }
  throw new Error('There was never room')
}
const adds = (text: string) => [{ edit: 'insertLine', after: 'start', line: { text } }]
const texts = (from: string, count = rounds): string[] => Array.from({ length: count }, (_, i) => `${from} ${i}`)
const newestFirst = (all: readonly string[]): readonly string[] => [...all].reverse()

it('T06 P03 lets go of files while people type, agents edit, drafts merge, files download and jobs run, and loses nothing [cap:WORK-H1]', async () => {
  const { boss, shared } = acme,
    agent = await agentOf(boss),
    makes = (title: string, who = boss, into = shared) => who.note(title, ['first'], into),
    [typed, edited, drafted, undone, read] = [
      await makes('Typed'),
      await makes('Edited'),
      await makes('Drafted'),
      await makes('Undone'),
      await makes('Read'),
    ],
    theirs = await makes('Theirs', other.boss, other.shared),
    [line = ''] = listIn(await boss.read(typed), 'text', Schema.Struct({ id: Schema.String })).map(({ id }) => id),
    live = goesLive(office, boss, typed)
  await live.next('welcome')
  let least = Infinity,
    working = true
  const types = async (): Promise<void> => {
    for (const [i, text] of texts('typed').entries()) {
      live.say(changing(i + 1, i + 1, [puts(line, text)]))
      const heard = await live.untilHeard((all) =>
        all.find((m) => (m.kind === 'changed' && m.yours === i + 1) || m.kind === 'refused' || m.kind === 'closed'),
      )
      expect(heard).toMatchObject({ kind: 'changed' })
    }
  }
  const edits = async (who: Caller, id: string): Promise<void> => {
    for (const text of texts('edited')) await done(() => who.tryEdit(id, adds(text)))
  }
  const drafts = async (): Promise<void> => {
    for (const text of texts('drafted', rounds / 2)) {
      const draft = idIn(await done(() => agent.tryEdit(drafted, adds(text), { draft: 'new' })), 'draft'),
        merged = await done(() =>
          agent.send('merge', { id: drafted, draft, baseRevision: 1, changeId: agent.changeId() }),
        )
      expect(merged).toMatchObject({ status: 'merged' })
    }
  }
  const undoes = async (): Promise<void> => {
    for (const text of texts('undone', rounds / 2)) {
      const change = idIn(await done(() => boss.tryEdit(undone, adds(text))), 'change')
      await done(() => boss.send('undo', { of: [change], changeId: boss.changeId() }))
    }
  }
  const downloads = async (): Promise<void> => {
    for (let i = 0; i < rounds; i++) {
      const { url } = await done(() => agent.send('download', { id: read, format: 'office' }))
      expect(url).toBeTypeOf('string')
      expect(await done(() => agent.send('fetch', { id: read, what: 'content' }))).toMatchObject({ revision: 1 })
    }
  }
  const letsGo = async (): Promise<void> => {
    while (working) {
      office.keeper.tidy(Infinity)
      least = Math.min(least, office.keeper.openFiles)
      await office.care.run()
    }
  }
  const letting = letsGo()
  try {
    await Promise.all([types(), edits(agent, edited), edits(other.boss, theirs), drafts(), undoes(), downloads()])
  } finally {
    working = false
    await letting
  }
  expect(faults).toEqual([])
  expect(least).toBeLessThan(3)
  expect(await boss.lines(typed)).toEqual([texts('typed').at(-1)])
  expect(await boss.lines(edited)).toEqual([...newestFirst(texts('edited')), 'first'])
  expect(await other.boss.lines(theirs)).toEqual([...newestFirst(texts('edited')), 'first'])
  expect(await boss.lines(drafted)).toEqual([...newestFirst(texts('drafted', rounds / 2)), 'first'])
  expect(await boss.lines(undone)).toEqual(['first'])
  live.leave()
}, 300_000)
