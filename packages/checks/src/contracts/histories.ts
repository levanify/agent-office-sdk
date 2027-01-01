import { createHash } from 'node:crypto'
import {
  taking,
  turnedInto,
  isRefusal,
  OpenArtifact,
  Recorded,
  type ArtifactType,
  type SettleContext,
} from '@office/core'
import { deck, read as readDeck, type DeckReader } from '@office/deck'
import { doc, read as readDocument, type DocReader } from '@office/doc'
import { readSheet, sheet, type WorkbookReader } from '@office/sheet'
import type { SessionRead } from '@office/draw'
import { Schema } from 'effect'
import { settling } from '../documents/sample-document.ts'
import { allOf, trialsOfDecks, trialsOfDocuments, trialsOfSheets, type Trials } from './every-edit.ts'

const Step = taking({
  edit: Schema.String,
  start: Schema.Int,
  recorded: Schema.Unknown,
  shows: Schema.String,
  showed: Schema.String,
})
const History = taking({ starts: Schema.Array(Schema.String), steps: Schema.Array(Step) })
export const Histories = taking({ spreadsheet: History, deck: History, document: History })
export type Histories = typeof Histories.Type
type Kind = keyof Histories
type Display = SessionRead['historyDisplay']

const asked = { after: undefined, limit: 1_000_000, role: 'owner' } as const,
  whats = ['outline', 'content', 'comments'] as const
const print = (...parts: readonly unknown[]): string =>
  createHash('sha256')
    .update(JSON.stringify(parts, (name, value: unknown) => (name === 'marks' ? undefined : value)))
    .digest('hex')
    .slice(0, 24)
const read = {
  spreadsheet: (book: WorkbookReader, historyDisplay?: Display) =>
    print(
      book.sheets.map((s) =>
        whats.map((what) => {
          const part = readSheet(book, {
            ...asked,
            historyDisplay,
            what,
            place: what === 'content' ? `'${s.name.replaceAll("'", "''")}'!A1:AZ400` : undefined,
          })
          return isRefusal(part) ? part.message : part
        }),
      ),
    ),
  deck: (d: DeckReader, historyDisplay?: Display) =>
    print(whats.map((what) => readDeck(d, { ...asked, what, place: undefined, historyDisplay }))),
  document: (d: DocReader, historyDisplay?: Display) =>
    print(
      whats.map((what) => {
        const part = readDocument(d, { ...asked, what, place: undefined, historyDisplay })
        return isRefusal(part) ? part.message : { ...part, text: [...(part.text ?? [])] }
      }),
    ),
} as const

interface Player<Reader, Writer extends Reader> {
  readonly type: ArtifactType<string, Reader, Writer>
  readonly shows: (reader: Reader, display?: Display) => string
  readonly settle: SettleContext
}
const bytesOf = (text: string): Uint8Array => new Uint8Array(Buffer.from(text, 'base64'))
function make<Reader, Writer extends Reader>(
  { type, shows, settle }: Player<Reader, Writer>,
  { starts, all }: Trials,
): Histories[Kind] {
  return {
    starts: starts.map((s) => Buffer.from(s).toString('base64')),
    steps: all.map((trial) => {
      const {
        start,
        context,
        edit: { edit },
      } = trial
      const file = new OpenArtifact(type, starts[start] ?? new Uint8Array()),
        showed = shows(file.reader),
        done = file.request(allOf(trial), context, settle, trial.guard)
      if ('refusal' in done) throw new Error(`${type.name} ${edit}: ${done.refusal.message}`)
      return { edit, start, recorded: done, shows: shows(file.reader), showed }
    }),
  }
}
function problems<Reader, Writer extends Reader>(
  { type, shows }: Player<Reader, Writer>,
  { starts, steps }: Histories[Kind],
  display?: Display,
): readonly string[] {
  return steps.flatMap(({ edit, start, recorded, shows: then, showed }) => {
    const report = (why: string): readonly string[] => [
      `BREAKS: ${type.name} ${edit}, as the last release recorded it, ${why}. It would hurt everyone: their history would be wrong`,
    ]
    try {
      const file = new OpenArtifact(type, bytesOf(starts[start] ?? '')),
        change = Schema.decodeUnknownSync(Recorded)(recorded)
      if (shows(file.reader, display) !== showed) return report('starts from a file that shows something else now')
      file.replay(change)
      if (shows(file.reader, display) !== then) return report('gives another file now')
      file.takeBack(change)
      return shows(file.reader, display) === showed ? [] : report('is not undone to the same file any more')
    } catch (problem) {
      return report(`cannot be repeated: ${problem instanceof Error ? problem.message.slice(0, 300) : String(problem)}`)
    }
  })
}
const atNine = { now: '2026-12-19T09:00:00', fresh: 'no' } as const
export const players = {
  spreadsheet: { type: sheet, shows: read.spreadsheet, settle: atNine },
  deck: { type: deck, shows: read.deck, settle: atNine },
  document: { type: doc, shows: read.document, settle: settling },
} as const

export function historiesNow(): Histories {
  const of = { spreadsheet: trialsOfSheets(), deck: trialsOfDecks(), document: trialsOfDocuments() }
  return Schema.decodeUnknownSync(JsonSafe)({
    spreadsheet: make(players.spreadsheet, of.spreadsheet),
    deck: make(players.deck, of.deck),
    document: make(players.document, of.document),
  })
}
const JsonSafe = turnedInto(Schema.Unknown, (value) =>
  Schema.decodeUnknownSync(Histories)(JSON.parse(JSON.stringify(value))),
)
export const historyProblems = (was: Histories, display?: Display): readonly string[] => [
  ...problems(players.spreadsheet, was.spreadsheet, display),
  ...problems(players.deck, was.deck, display),
  ...problems(players.document, was.document, display),
]
