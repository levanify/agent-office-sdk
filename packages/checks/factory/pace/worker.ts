import { OpenArtifact, type ArtifactType, type Context, type RawEdit } from '@office/core'
import { deck, openSnapshot as openDeck, writeDeck } from '@office/deck'
import { doc, openSnapshot as openDocument, writeDocument } from '@office/doc'
import { openSnapshot as openSheet, sheet, writeWorkbook } from '@office/sheet'

const now = '2026-12-19T00:00:00Z',
  warmUps = 25,
  rounds = 25
function contextOf(): Context {
  let made = 0
  return {
    ids: { next: () => `k${(++made).toString(36)}` },
    author: 'u_me',
    now,
    linked: () => undefined,
    upload: () => undefined,
  }
}
function fastest(work: () => void): number {
  const times: number[] = []
  for (let i = 0; i < warmUps + rounds; i++) {
    const from = process.threadCpuUsage()
    work()
    const { user, system } = process.threadCpuUsage(from)
    if (i >= warmUps) times.push((user + system) / 1000)
  }
  return Math.min(...times)
}
function timesOf<Reader, Writer extends Reader>(
  type: ArtifactType<string, Reader, Writer>,
  build: readonly RawEdit[],
  change: readonly RawEdit[],
  write: (snapshot: Uint8Array) => Uint8Array,
  open: (snapshot: Uint8Array) => unknown,
): Readonly<Record<string, number>> {
  const file = new OpenArtifact(type, type.empty('Pace')),
    context = contextOf(),
    asks = (edits: readonly RawEdit[]) => {
      const done = file.request(edits, context, { now, fresh: 'no' })
      if ('refusal' in done) throw new Error(done.refusal.message)
      return done
    }
  asks(build)
  const snapshot = file.save()
  return {
    [`${type.name}: change and undo`]: fastest(() => {
      file.takeBack(asks(change))
    }),
    [`${type.name}: save`]: fastest(() => {
      file.save()
    }),
    [`${type.name}: open`]: fastest(() => {
      open(snapshot)
    }),
    [`${type.name}: make the Office file`]: fastest(() => {
      write(snapshot)
    }),
  }
}
const many = <T>(count: number, make: (i: number) => T): readonly T[] =>
    Array.from({ length: count }, (_, i) => make(i)),
  sentence = 'Revenue grew in every region because more customers renewed'
const products = {
  spreadsheet: () =>
    timesOf(
      sheet,
      [
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: many(3000, (i) => [i, `=A${i + 1}*2`, `=SUM(A${Math.max(1, i - 9)}:A${i + 1})`, `Row ${i}`]),
        },
      ],
      [{ edit: 'setCells', at: 'Sheet1!A1', values: many(300, (i) => [i * 3]) }],
      (snapshot) => writeWorkbook(openSheet(snapshot), { copy: 'full', now }).bytes,
      openSheet,
    ),
  deck: () =>
    timesOf(
      deck,
      many(40, (i) => ({ edit: 'addSlide', layout: 'Title Only', where: 'end', title: `${sentence}, ${i}` })),
      [{ edit: 'replaceText', find: 'Revenue', replacement: 'Income' }],
      (snapshot) => writeDeck(openDeck(snapshot)).bytes,
      openDeck,
    ),
  document: () =>
    timesOf(
      doc,
      many(20, () => ({ edit: 'insertBlocks', where: 'start', blocks: many(20, () => ({ paragraph: sentence })) })),
      [{ edit: 'replaceText', find: 'Revenue', replacement: 'Income' }],
      (snapshot) => writeDocument(openDocument(snapshot), { copy: 'full' }).bytes,
      openDocument,
    ),
}
const memory = (): number => {
  globalThis.gc?.()
  return process.memoryUsage().heapUsed / 1024 / 1024
}
const [asked] = process.argv.slice(2)
if (asked !== 'spreadsheet' && asked !== 'deck' && asked !== 'document') throw new Error('Name one product')
const before = memory(),
  times = products[asked]()
process.stdout.write(`${JSON.stringify({ ...times, [`${asked}: memory left over`]: memory() - before })}\n`)
