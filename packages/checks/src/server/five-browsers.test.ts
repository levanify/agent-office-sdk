import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { decks, documents, sheets, smallStory } from '../long-runs/server-runs.ts'
import { Turns } from '../long-runs/turns.ts'
import { seededNumbers } from '@office/draw'
import { EveryFault } from './every-fault.ts'
import { runFiveBrowsers } from './five-browsers.ts'
import { FolderPeople } from './folder-chains.ts'
import { Servers } from './live-file.ts'
import { MergeStops } from './merge-stops.ts'

const turns = (seed: number): Turns => new Turns(seed, seededNumbers(seed))
describe('several people, real connections and two servers', () => {
  let servers: Servers
  beforeAll(async () => { servers = await Servers.start() }, 300_000)
  afterAll(async () => { await servers.close() })

  it('E01 shows five browsers one workbook in the end, with lost and repeated messages, changed rows and a new owning server', async () => {
    const { wrong, counts } = await runFiveBrowsers(servers, turns(1), 40, sheets())
    expect([wrong, (counts['saved'] ?? 0) > 5]).toEqual([undefined, true])
  }, 900_000)
  it('E01 shows five browsers one deck in the end, with the same faults', async () => {
    const { wrong, counts } = await runFiveBrowsers(servers, turns(1), 40, decks())
    expect([wrong, (counts['saved'] ?? 0) > 5]).toEqual([undefined, true])
  }, 900_000)
  it('E01 shows five browsers one document in the end, with the same faults', async () => {
    const { wrong, counts } = await runFiveBrowsers(servers, turns(1), 40, documents())
    expect([wrong, (counts['saved'] ?? 0) > 5]).toEqual([undefined, true])
  }, 900_000)
  it('E01 keeps every change once, whichever message is cut off or comes as another server takes the file', async () => {
    const every = await EveryFault.count(servers, sheets(), smallStory), wrong: string[] = []
    expect(every.cases.length).toBeGreaterThan(60)
    wrong.push(...(await Promise.all(every.cases.filter((_, i) => i % 11 === 0).map((one) => every.play(one)))).filter((found) => found !== undefined))
    expect(wrong).toEqual([])
  }, 900_000)
  it('G02 never puts a folder inside itself and loses no file, while five people move, rename, remove and undo folders at once', async () => {
    const people = await FolderPeople.start()
    try { expect((await people.run(turns(1), 25)).wrong).toBeUndefined() } finally { await people.close() }
  }, 900_000)
  it('E09 merges all of a draft over two files or nothing, when the server stops in the middle or just after the last step', async () => {
    const all = await MergeStops.start(), wrong: string[] = [], left = new Set<string>()
    try {
      const { messages } = await all.stops(Number.MAX_SAFE_INTEGER)
      for (const [sent, last] of [[0, 'is cut'], [messages >> 2, 'is cut'], [messages >> 1, 'is cut'], ...[4, 3, 2, 1].flatMap((back) => [[messages - back, 'is cut'], [messages - back, 'goes, and nothing comes back']] as const)] as const) {
        const one = await all.stops(sent, 'nothing', 'nothing', last)
        left.add(one.left)
        if (one.wrong !== undefined) wrong.push(one.wrong)
      }
    } finally { await all.close() }
    expect([wrong, left.size]).toEqual([[], 2])
  }, 900_000)
})
