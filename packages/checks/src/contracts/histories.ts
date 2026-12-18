import { createHash } from 'node:crypto'
import { isRefusal, OpenArtifact, Recorded, type ArtifactType, type Context, type RawEdit, type SettleContext } from '@office/core'
import { deck, read as readDeck, type DeckReader } from '@office/deck'
import { doc, read as readDocument, type DocReader } from '@office/doc'
import { readSheet, sheet, type WorkbookReader } from '@office/sheet'
import { z } from 'zod'
import { atNine, calculated, contextOf } from '../../../sheet/src/changing/on-the-rich-workbook.ts'
import { everyEdit as sheetEdits } from '../../../sheet/src/changing/every-edit.data.ts'
import { everyEdit as deckEdits } from '../decks/edit-cases.ts'
import { filled, TryDeck } from '../decks/try-deck.ts'
import { editsOfExample } from '../documents/edit-cases.ts'
import { contextFrom, sampleDocument, settling } from '../documents/sample-document.ts'
import { trackedDocument } from '../documents/tracked-document.ts'

const Step = z.strictObject({ edit: z.string(), start: z.int(), recorded: z.unknown(), shows: z.string(), showed: z.string() }).readonly()
const History = z.strictObject({ starts: z.array(z.string()).readonly(), steps: z.array(Step).readonly() }).readonly()
export const Histories = z.strictObject({ spreadsheet: History, deck: History, document: History }).readonly()
export type Histories = z.infer<typeof Histories>
type Kind = keyof Histories

const asked = { after: undefined, limit: 1_000_000, role: 'owner' } as const, whats = ['outline', 'content', 'comments'] as const
const print = (...parts: readonly unknown[]): string => createHash('sha256').update(JSON.stringify(parts, (name, value: unknown) => (name === 'marks' ? undefined : value))).digest('hex').slice(0, 24)
const read = {
  spreadsheet: (book: WorkbookReader) => print(book.sheets.map((s) => whats.map((what) => { const part = readSheet(book, { ...asked, what, place: what === 'content' ? `'${s.name.replaceAll("'", "''")}'!A1:AZ400` : undefined }); return isRefusal(part) ? part.message : part }))),
  deck: (d: DeckReader) => print(whats.map((what) => readDeck(d, { ...asked, what, place: undefined }))),
  document: (d: DocReader) => print(whats.map((what) => { const part = readDocument(d, { ...asked, what, place: undefined }); return isRefusal(part) ? part.message : { ...part, text: [...(part.text ?? [])] } })),
} as const

interface Player<Reader, Writer extends Reader> { readonly type: ArtifactType<string, Reader, Writer>; readonly shows: (reader: Reader) => string; readonly settle: SettleContext }
interface Case { readonly edit: string; readonly start: number; readonly edits: readonly RawEdit[]; readonly context: Context }
const bytesOf = (text: string): Uint8Array => new Uint8Array(Buffer.from(text, 'base64'))
function make<Reader, Writer extends Reader>({ type, shows, settle }: Player<Reader, Writer>, starts: readonly Uint8Array[], cases: readonly Case[]): Histories[Kind] {
  return { starts: starts.map((s) => Buffer.from(s).toString('base64')), steps: cases.map(({ edit, start, edits, context }) => {
    const file = new OpenArtifact(type, starts[start] ?? new Uint8Array()), showed = shows(file.reader), done = file.request(edits, context, settle)
    if ('refusal' in done) throw new Error(`${type.name} ${edit}: ${done.refusal.message}`)
    return { edit, start, recorded: done, shows: shows(file.reader), showed }
  }) }
}
function problems<Reader, Writer extends Reader>({ type, shows }: Player<Reader, Writer>, { starts, steps }: Histories[Kind]): readonly string[] {
  return steps.flatMap(({ edit, start, recorded, shows: then, showed }) => {
    const report = (why: string): readonly string[] => [`BREAKS: ${type.name} ${edit}, as the last release recorded it, ${why}. It would hurt everyone: their history would be wrong`]
    try {
      const file = new OpenArtifact(type, bytesOf(starts[start] ?? '')), change = Recorded.parse(recorded)
      if (shows(file.reader) !== showed) return report('starts from a file that shows something else now')
      file.replay(change)
      if (shows(file.reader) !== then) return report('gives another file now')
      file.takeBack(change)
      return shows(file.reader) === showed ? [] : report('is not undone to the same file any more')
    } catch (problem) { return report(`cannot be repeated: ${problem instanceof Error ? problem.message.slice(0, 300) : String(problem)}`) }
  })
}
const players = { spreadsheet: { type: sheet, shows: read.spreadsheet, settle: atNine }, deck: { type: deck, shows: read.deck, settle: atNine }, document: { type: doc, shows: read.document, settle: settling } } as const

export function historiesNow(): Histories {
  const slides = filled().save(), tried = new TryDeck(slides, { linked: { number: 48.2, shown: '48.2', mark: 'q/r_1|one' } })
  return JsonSafe.parse({
    spreadsheet: make(players.spreadsheet, [calculated()], sheetEdits.flatMap(({ edit, inputs }) => inputs.map((input) => ({ edit, start: 0, edits: [{ edit, ...input }], context: contextOf() })))),
    deck: make(players.deck, [slides], deckEdits.flatMap(({ edit, inputs }) => inputs.map((input) => ({ edit, start: 0, edits: [{ edit, ...input }], context: tried.context() })))),
    document: make(players.document, [sampleDocument(), trackedDocument()], doc.edits.map((e) => ({ edit: e.name, start: e.name === 'reviewChanges' ? 1 : 0, edits: editsOfExample(e.name, e.example), context: contextFrom('e') }))),
  })
}
const JsonSafe = z.unknown().transform((value) => Histories.parse(JSON.parse(JSON.stringify(value))))
export const historyProblems = (was: Histories): readonly string[] => [...problems(players.spreadsheet, was.spreadsheet), ...problems(players.deck, was.deck), ...problems(players.document, was.document)]
