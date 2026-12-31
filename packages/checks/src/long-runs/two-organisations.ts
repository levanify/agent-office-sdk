import { Schema } from 'effect'
import { giving } from '@office/core'
import { company, idIn, listIn, type Caller, type Company } from '../server/test-office.ts'
import { goesLive } from '../server/live-person.ts'
import { realOffice } from '../access/office-with-real-files.ts'
import type { LongRun, Ran } from './frame.ts'
import type { Turns } from './turns.ts'

const Cells = Schema.Array(Schema.Array(giving(Schema.Struct({ value: Schema.optional(Schema.Unknown) }).fields))),
  Hit = Schema.Struct({ id: Schema.String }),
  rows = 12
interface Side {
  readonly name: string
  readonly boss: Caller
  readonly id: string
  readonly base: number
  readonly cells: ReadonlyMap<number, number>
  readonly changes: (row: number, value: number) => void
  readonly heard: () => string
}
const sideOf = async ({ boss, shared }: Company, name: string, base: number): Promise<Side> => {
  const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Model', in: shared })),
    live = goesLive(boss.office, boss, id)
  await live.next('welcome')
  await boss.edit(id, [
    { edit: 'setCells', at: 'Sheet1!A1', values: Array.from({ length: rows }, (_, n) => [base + n, `=A${n + 1}*2`]) },
    { edit: 'setCells', at: 'Sheet1!C1', values: [[`=SUM(A1:A${rows})`]] },
  ])
  const cells = new Map(Array.from({ length: rows }, (_, n) => [n, base + n]))
  return {
    name,
    boss,
    id,
    base,
    cells,
    changes: (row, value) => {
      cells.set(row, value)
    },
    heard: () => JSON.stringify(live.heard),
  }
}
async function puts({ boss, id, base, changes }: Side, row: number, step: number): Promise<void> {
  const value = base + 1_000 + step
  await boss.edit(id, [{ edit: 'setCells', at: `Sheet1!A${row + 1}`, values: [[value]] }])
  changes(row, value)
}
async function wrongIn({ name, boss, id, cells }: Side): Promise<string | undefined> {
  const its = Schema.decodeUnknownSync(Cells)((await boss.read(id, { place: `Sheet1!A1:C${rows}` }))['cells']),
    sum = [...cells.values()].reduce((a, b) => a + b, 0)
  for (const [row, value] of cells) {
    const [one, two] = its[row] ?? []
    if (one?.value !== value || two?.value !== value * 2)
      return `${name} shows ${JSON.stringify([one?.value, two?.value])} in row ${row + 1} instead of ${value} and ${value * 2}`
  }
  return its[0]?.[2]?.value === sum
    ? undefined
    : `${name} shows the sum ${JSON.stringify(its[0]?.[2]?.value)} instead of ${sum}`
}
async function play(turns: Turns, length: number, acme: Company, rival: Company): Promise<Ran> {
  const sides = [await sideOf(acme, 'acme', 10_000_000), await sideOf(rival, 'rival', 70_000_000)] as const,
    counts = { edits: 0, together: 0, inTurn: 0 },
    foreign = [/\b(?:7|14)\d{7}\b/, /\b(?:1|2)0\d{6}\b/] as const
  for (const step of turns.steps(length)) {
    const row = Math.floor(turns.next() * rows),
      together = turns.next() < 0.7
    if (together) await Promise.all(sides.map((side) => puts(side, row, step)))
    else for (const side of sides) await puts(side, row, step)
    counts.edits += 2
    counts[together ? 'together' : 'inTurn']++
    turns.say(`${step}: A${row + 1} ${together ? 'at the same moment' : 'in turn'}`)
    for (const wrong of await Promise.all(sides.map(wrongIn)))
      if (wrong !== undefined) return { wrong: `Two organisations were mixed\n${wrong}`, counts }
  }
  for (const [n, side] of sides.entries()) {
    const { boss, id, name } = side,
      found = listIn(await boss.do('search', { query: 'Model', limit: 50 }), 'results', Hit).map((h) => h.id),
      other = sides[1 - n]
    if (other !== undefined && found.includes(other.id)) return { wrong: `${name} finds a file of the other`, counts }
    if (foreign[n === 0 ? 0 : 1].test(side.heard())) return { wrong: `${name} heard a number of the other`, counts }
    if (other !== undefined && JSON.stringify(await boss.send('fetch', { id: other.id })).includes('Model'))
      return { wrong: `${name} opens a file of the other ${id}`, counts }
  }
  return { wrong: undefined, counts }
}
export const twoOrganisations: LongRun = {
  proves: 'O02',
  says: 'Two organisations change the same cells of two spreadsheets on one server, at the same moment or in turn, and each sees only its own numbers',
  length: 50,
  opens: async () => {
    const its = await realOffice(),
      acme = await company(its.office, 'acme'),
      rival = await company(its.office, 'rival')
    return {
      play: async (turns, { length }) => {
        const ran = await play(turns, length, acme, rival)
        return its.noted.length > 0 && ran.wrong === undefined
          ? { ...ran, wrong: `The server noted an error\n${String(its.noted[0])}` }
          : ran
      },
      close: its.close,
    }
  },
}
