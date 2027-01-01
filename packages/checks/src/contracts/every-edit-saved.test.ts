import {
  giving,
  readAs,
  isRefusal,
  OpenArtifact,
  Recorded,
  type ArtifactType,
  type Context,
  type Refusal,
  type SettleContext,
} from '@office/core'
import { read as showDeck, readDeck, writeDeck, type DeckReader } from '@office/deck'
import { read as showDocument, readDocument, writeDocument, type DocReader } from '@office/doc'
import { checkPackage, OfficePackage, textOfBytes, unpackFiles } from '@office/ooxml'
import { leaveAsOffice, readSheet, readWorkbook, type WorkbookReader } from '@office/sheet'
import { beforeAll, describe, expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { trialsOfDecks, trialsOfDocuments, trialsOfSheets, type Trials } from './every-edit.ts'
import { players } from './histories.ts'

interface InOffice<Reader, Writer extends Reader> {
  readonly type: ArtifactType<string, Reader, Writer>
  readonly shows: (reader: Reader) => string
  readonly settle: SettleContext
  readonly writes: (reader: Reader) => Uint8Array | Refusal
  readonly reads: (bytes: Uint8Array) => Reader
}
const asked = { after: undefined, limit: 1_000_000, role: 'owner' } as const,
  whats = ['outline', 'content', 'comments'] as const
const Remarks = Schema.Array(
    giving({
      place: Schema.String,
      text: Schema.String,
      at: Schema.String,
      id: Schema.optional(Schema.String),
      replyTo: Schema.optional(Schema.String),
    }),
  ),
  notFromOffice = new Set(['marks', 'id'])
const remarks = (value: unknown): readonly string[] => {
  const all = Schema.decodeUnknownSync(Remarks)(value),
    textOf = new Map(all.map((c) => [c.id, c.text]))
  return all
    .filter((c) => c.place !== 'A place that was deleted')
    .map(({ place, text, at, id: _id, replyTo, ...more }) =>
      JSON.stringify([
        place,
        text,
        at,
        more,
        replyTo === undefined ? 'begins' : `answers ${textOf.get(replyTo) ?? 'nothing'}`,
      ]),
    )
    .toSorted()
}
const said = (parts: unknown): string =>
  JSON.stringify(parts, (name, value: unknown) => {
    if (notFromOffice.has(name)) return undefined
    if (name === 'comments') return remarks(value)
    if (typeof value !== 'string') return value
    return name === 'state' && value === 'saved'
      ? 'calculated'
      : value.replaceAll(/\b[ks]_[0-9a-z]+(?:\/\w+)?/g, 'its place')
  })
const saidBy = {
  spreadsheet: (book: WorkbookReader) =>
    said(
      book.sheets.map((s) =>
        whats.map((what) =>
          readSheet(book, {
            ...asked,
            what,
            place: what === 'content' ? `'${s.name.replaceAll("'", "''")}'!A1:AZ400` : undefined,
          }),
        ),
      ),
    ),
  deck: (d: DeckReader) => said(whats.map((what) => showDeck(d, { ...asked, what, place: undefined }))),
  document: (d: DocReader) =>
    said(
      whats.map((what) => {
        const part = showDocument(d, { ...asked, what, place: undefined })
        return isRefusal(part) ? part : { ...part, text: [...(part.text ?? [])] }
      }),
    ),
} as const
function firstDifference(a: string, b: string): string {
  let at = 0
  while (at < a.length && a[at] === b[at]) at++
  return `${a.slice(Math.max(0, at - 60), at + 60)} <> ${b.slice(Math.max(0, at - 60), at + 60)}`
}
const inOrder = (_: string, value: unknown): unknown =>
  typeof value !== 'object' || value === null || Array.isArray(value)
    ? value
    : Object.fromEntries(Object.entries(value).toSorted(([a], [b]) => (a < b ? -1 : 1)))
const WithStyles = giving({ styles: Schema.Array(Schema.Unknown) }),
  read = (bytes: Uint8Array) => Schema.decodeUnknownSync(Schema.Json)(JSON.parse(textOfBytes(bytes)))
const stylesIn = (bytes: Uint8Array): number => {
  const book = unpackFiles(bytes).get('book.json')
  return book === undefined ? 0 : Schema.decodeUnknownSync(WithStyles)(read(book)).styles.length
}
function inside(bytes: Uint8Array, styles = stylesIn(bytes)): string {
  return JSON.stringify(
    [...unpackFiles(bytes)]
      .toSorted(([a], [b]) => (a < b ? -1 : 1))
      .map(([path, part]) => {
        if (!path.endsWith('.json')) return [path, textOfBytes(part)]
        const all = read(part),
          book = readAs(WithStyles, all)
        return [
          path,
          Result.isSuccess(book) && path === 'book.json'
            ? { ...book.success, styles: book.success.styles.slice(0, styles) }
            : all,
        ]
      }),
    inOrder,
  )
}
function withSameIds(context: Context): { readonly first: Context; readonly again: Context } {
  const given: string[] = []
  let repeated = 0
  return {
    first: {
      ...context,
      ids: {
        next: () => {
          const id = context.ids.next()
          given.push(id)
          return id
        },
      },
    },
    again: { ...context, ids: { next: () => given[repeated++] ?? context.ids.next() } },
  }
}
const lastValuesOfLostLinks = (shown: string): string =>
  shown.replaceAll(
    /\{"state":"calculated","value":([^,{}]+),"formula":"=\[1\]Plan![^"]*"\}/g,
    '{"state":"typed","value":$1}',
  )
function leftInOffice<Reader, Writer extends Reader>(
  { shows, type, writes, reads }: InOffice<Reader, Writer>,
  reader: Reader,
): readonly string[] {
  const office = writes(reader)
  if (isRefusal(office)) return [`cannot leave as an Office file: ${office.message}`]
  const shown = lastValuesOfLostLinks(shows(reader)),
    faults = checkPackage(OfficePackage.open(office)),
    back = shows(new OpenArtifact(type, type.save(reads(office))).reader)
  return [
    ...(faults.length === 0
      ? []
      : [
          `leaves a file that is not valid: ${faults
            .slice(0, 3)
            .map((f) => `${f.part} ${f.place} ${f.message}`)
            .join('. ')}`,
        ]),
    ...(back === shown
      ? []
      : [`is something else when Office's file is opened again: ${firstDifference(shown, back)}`]),
  ]
}
function problems<Reader, Writer extends Reader>(
  provider: InOffice<Reader, Writer>,
  { starts, all }: Trials,
): { readonly saved: readonly string[]; readonly repeated: readonly string[] } {
  const { type, shows, settle, writes } = provider,
    saved: string[] = [],
    repeated: string[] = []
  for (const { start, before, edit, context, guard, keptFromOffice } of all) {
    const file = new OpenArtifact(type, starts[start] ?? new Uint8Array()),
      name = `${type.name} ${JSON.stringify(edit).slice(0, 160)}`,
      first = file.request(before, context, settle)
    if ('refusal' in first) {
      saved.push(`${name} cannot begin: ${first.refusal.message}`)
      continue
    }
    const was = file.save(),
      came = new OpenArtifact(type, type.save(new OpenArtifact(type, was).reader)),
      ids = withSameIds(context),
      done = file.request([edit], ids.first, settle, guard)
    if ('refusal' in done) {
      saved.push(`${name} is refused: ${done.refusal.message}`)
      continue
    }
    const after = file.save(),
      shown = shows(file.reader),
      leaving = keptFromOffice === undefined ? file : new OpenArtifact(type, after)
    if (keptFromOffice !== undefined) {
      const kept = writes(leaving.reader)
      if (!isRefusal(kept) || kept.refused !== keptFromOffice.refused)
        saved.push(`${name} reaches an Office file that cannot hold it`)
      const lifted = leaving.request([keptFromOffice.until], context, settle, guard)
      if ('refusal' in lifted) saved.push(`${name} cannot be lifted: ${lifted.refusal.message}`)
    }
    saved.push(...leftInOffice(provider, leaving.reader).map((problem) => `${name} ${problem}`))
    if (inside(type.save(new OpenArtifact(type, after).reader)) !== inside(after))
      saved.push(`${name} is something else when our own file is opened again`)
    const copy = new OpenArtifact(type, new Uint8Array(was)),
      recorded = Schema.decodeUnknownSync(Recorded)(JSON.parse(JSON.stringify(done)))
    copy.replay(recorded)
    if (inside(copy.save()) !== inside(after)) repeated.push(`${name} gives another file when it is replayed`)
    copy.takeBack(recorded)
    if (inside(copy.save(), stylesIn(was)) !== inside(was))
      repeated.push(`${name} leaves something when it is taken back on a copy`)
    const again = came.request([edit], ids.again, settle, guard)
    if ('refusal' in again)
      repeated.push(`${name} is refused in the file that was saved and opened: ${again.refusal.message}`)
    else if (shows(came.reader) !== shown)
      repeated.push(
        `${name} gives something else in the file that was saved and opened: ${firstDifference(shown, shows(came.reader))}`,
      )
  }
  return { saved, repeated }
}
const { spreadsheet, deck, document } = players
function sheetsWithRealDrawings(): Trials {
  const all = trialsOfSheets(),
    starts = all.starts.map((bytes) => {
      const file = new OpenArtifact(spreadsheet.type, bytes),
        [trial] = all.all
      if (trial !== undefined)
        file.request(
          [{ edit: 'deleteShapes', shapes: ['Revenue!Logo', 'Revenue!Chart 1'] }],
          trial.context,
          spreadsheet.settle,
        )
      return file.save()
    })
  return { ...all, starts }
}
const kinds = [
  [
    'spreadsheet',
    sheetsWithRealDrawings,
    (all: Trials) =>
      problems(
        {
          ...spreadsheet,
          shows: saidBy.spreadsheet,
          writes: (book) => {
            const left = leaveAsOffice(book, 'full', '2026-12-19T00:00:00Z')
            return isRefusal(left) ? left : left.bytes
          },
          reads: (bytes) => readWorkbook(bytes, { title: 'Book', zone: 'UTC' }).book,
        },
        all,
      ),
  ],
  [
    'deck',
    trialsOfDecks,
    (all: Trials) =>
      problems(
        {
          ...deck,
          shows: saidBy.deck,
          writes: (d) => writeDeck(d).bytes,
          reads: (bytes) => readDeck(bytes, 'Deck').deck,
        },
        all,
      ),
  ],
  [
    'document',
    trialsOfDocuments,
    (all: Trials) =>
      problems(
        {
          ...document,
          shows: saidBy.document,
          writes: (d) => writeDocument(d, { copy: 'full' }).bytes,
          reads: (bytes) => readDocument(bytes, 'Document').doc,
        },
        all,
      ),
  ],
] as const
describe.each(kinds)('every edit of a %s, saved', (_, trials, run) => {
  let missing: readonly string[], found: ReturnType<typeof run>
  beforeAll(() => {
    const all = trials()
    ;({ missing } = all)
    found = run(all)
  }, 900_000)
  it('A02 A03 is tried here, also a new one', () => {
    expect(missing).toEqual([])
  })
  it('A02 leaves a file that is valid in Office and opens the same again', () => {
    expect(found.saved).toEqual([])
  })
  it('A03 does the same when it is replayed, taken back, and done again in the file that was saved and opened', () => {
    expect(found.repeated).toEqual([])
  })
})
it('F05 leaves the last values of two formulas without their workbook link and every other formula as it is [cap:SH-73]', () => {
  const [start] = trialsOfSheets().starts
  if (start === undefined) throw new Error('No workbook to start from')
  const book = new OpenArtifact(spreadsheet.type, start).reader,
    left = leaveAsOffice(book, 'full', '2026-12-19T00:00:00Z')
  if (isRefusal(left)) throw new Error(left.message)
  const modelOf = (one: WorkbookReader): string =>
    said(readSheet(one, { ...asked, what: 'content', place: "'Model'!A7:A9" }))
  expect(modelOf(book)).toContain(
    '[{"state":"calculated","value":7,"formula":"=[1]Plan!B2"}],[{"state":"calculated","value":21,"formula":"=[1]Plan!B2*B2"}],[{"state":"calculated","value":8,"formula":"=A7+1"}]',
  )
  expect(modelOf(readWorkbook(left.bytes, { title: 'Book', zone: 'UTC' }).book)).toContain(
    '[{"state":"typed","value":7}],[{"state":"typed","value":21}],[{"state":"calculated","value":8,"formula":"=A7+1"}]',
  )
})
