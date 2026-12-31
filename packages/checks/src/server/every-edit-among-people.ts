import { fileToEmbed } from '../decks/files-to-embed.ts'
import { giving, readAs, isRefusal, OpenArtifact, type RawEdit, type Refusal } from '@office/core'
import { writeDeck, openSnapshot as openDeck } from '@office/deck'
import { openSnapshot as openDocument, writeDocument } from '@office/doc'
import type { Reply } from '@office/server'
import { openSnapshot as openSheet, sheet, writeWorkbook } from '@office/sheet'
import { Result, Schema } from 'effect'
import { trialsOfDecks, trialsOfDocuments, trialsOfSheets, type Trial } from '../contracts/every-edit.ts'
import { moviePoster, syntheticMovie, syntheticWave } from '../decks/try-deck.ts'
import { contextFrom } from '../documents/sample-document.ts'
import { sent, type Files } from './changed-in-office.ts'
import { pause } from './faulty-door.ts'
import { cellsForExcel, neededOnAServer, type Needed } from './needed-on-a-server.ts'
import { good, idIn, listIn, numberIn, type Caller } from './test-office.ts'
import { withWhatOnlyExcelKnows } from './uploaded-for-examples.ts'

export type Kind = 'spreadsheet' | 'deck' | 'document'
const trials = { spreadsheet: trialsOfSheets, deck: trialsOfDecks, document: trialsOfDocuments } as const,
  endings = { spreadsheet: 'xlsx', deck: 'pptx', document: 'docx' } as const
const written_ = {
  spreadsheet: (s: Uint8Array) => writeWorkbook(openSheet(s), { copy: 'full', now: '2026-12-19T00:00:00Z' }).bytes,
  deck: (s: Uint8Array) => writeDeck(openDeck(s)).bytes,
  document: (s: Uint8Array) => writeDocument(openDocument(s), { copy: 'full' }).bytes,
} as const
const png = Uint8Array.from(
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==',
      'base64',
    ),
  ),
  RawEdits = Schema.Array(giving({ edit: Schema.String }))

export interface Look {
  readonly request: string
  readonly seen: readonly string[]
  readonly baseRevision: number
}
export interface Ready {
  readonly id: string
  readonly edit: RawEdit
  readonly done: readonly string[]
}
const renamed = (edits: readonly RawEdit[], names: ReadonlyMap<string, string>): readonly RawEdit[] =>
  Schema.decodeUnknownSync(RawEdits)(
    JSON.parse([...names].reduce((now, [from, to]) => now.replaceAll(`"${from}"`, `"${to}"`), JSON.stringify(edits))),
  )
async function patiently(asks: () => Promise<Reply | Refusal>): Promise<Reply | Refusal> {
  for (let tries = 0; ; tries++) {
    const reply = await asks()
    if (tries === 20 || !isRefusal(reply) || reply.refused !== 'again') return reply
    await pause(500)
  }
}
function withWhatExcelKnows(): Uint8Array {
  const book = new OpenArtifact(sheet, sheet.empty('From Excel')),
    made = book.request(cellsForExcel, contextFrom('c'), { now: '2026-12-19T00:00:00', fresh: 'no' })
  if ('refusal' in made) throw new Error(made.refusal.message)
  return withWhatOnlyExcelKnows(written_.spreadsheet(book.save()))
}
export type Answer =
  | { readonly is: 'done'; readonly change: string; readonly revision: number; readonly says: string }
  | { readonly is: 'refused'; readonly why: string; readonly message: string; readonly says: string }
function answerOf(reply: Reply | Refusal): Answer {
  if (isRefusal(reply))
    return {
      is: 'refused',
      why: reply.refused,
      message: reply.message,
      says: `refused, ${reply.refused}: ${reply.message}`,
    }
  const status = String(reply['status'])
  return status === 'done'
    ? { is: 'done', change: idIn(reply, 'change'), revision: numberIn(reply), says: 'done' }
    : { is: 'refused', why: 'waits', message: status, says: status }
}
export class EveryEdit {
  readonly #files: Files
  readonly #ids: ReadonlyMap<number, string>
  readonly #names: ReadonlyMap<string, string>
  readonly #pictures: ReadonlyMap<Caller, ReadonlyMap<string, string>>
  readonly #fromExcel: string | undefined
  readonly kind: Kind
  readonly trials: readonly Trial[]
  readonly missing: readonly string[]
  constructor(
    kind: Kind,
    files: Files,
    all: readonly Trial[],
    missing: readonly string[],
    ids: ReadonlyMap<number, string>,
    names: ReadonlyMap<string, string>,
    pictures: ReadonlyMap<Caller, ReadonlyMap<string, string>>,
    fromExcel: string | undefined,
  ) {
    this.#fromExcel = fromExcel
    this.kind = kind
    this.#pictures = pictures
    this.#files = files
    this.trials = all
    this.missing = missing
    this.#ids = ids
    this.#names = names
  }
  #here(edits: readonly RawEdit[], comment: string | undefined): readonly RawEdit[] {
    return renamed(edits, this.#names).map((e) => (comment !== undefined && 'comment' in e ? { ...e, comment } : e))
  }
  async ask(who: Caller, id: string, basis: Look, edit: RawEdit, changeId = who.changeId()): Promise<Answer> {
    return answerOf(
      await patiently(() =>
        who.send('edit', { id, ...basis, edits: renamed([edit], this.#pictures.get(who) ?? new Map()), changeId }),
      ),
    )
  }
  async ready({ start, before, edit: tried }: Trial): Promise<Ready> {
    const { mia } = this.#files,
      all: Readonly<Record<string, Needed>> = neededOnAServer[this.kind],
      needed = all[tried.edit],
      id = (needed?.isFromExcel === true ? this.#fromExcel : this.#ids.get(start)) ?? '',
      done: string[] = [],
      first = needed?.before ?? before
    if (first.length > 0)
      done.push(
        idIn(await mia.edit(id, renamed(this.#here(first, undefined), this.#pictures.get(mia) ?? new Map())), 'change'),
      )
    const asked = needed?.edit ?? tried,
      comment =
        'comment' in asked
          ? listIn(
              await mia.do('fetch', { id, what: 'comments' }),
              'comments',
              giving({ id: Schema.String, text: Schema.String }),
            ).find((c) => c.text === 'Please check this')?.id
          : undefined,
      [edit = asked] = this.#here([asked], comment)
    return { id, edit, done }
  }
}
const created = async (who: Caller, input: Readonly<Record<string, unknown>>): Promise<string> => {
  const changeId = who.changeId()
  return idIn(good(await patiently(() => who.send('create', { ...input, changeId }))))
}
export async function everyEditOf(files: Files, kind: Kind, commenter: Caller): Promise<EveryEdit> {
  const { boss, mia, acme } = files,
    uploads = [boss, mia, commenter],
    { starts, all, missing } = trials[kind](),
    ids = new Map<number, string>(),
    model = await created(boss, { type: 'spreadsheet', title: 'Source', in: acme.shared })
  await boss.edit(model, [
    { edit: 'addSheet', name: 'Model' },
    { edit: 'setCells', at: 'Model!C12', values: [[48.2]] },
  ])
  const pictures = new Map<Caller, ReadonlyMap<string, string>>()
  for (const who of uploads)
    pictures.set(
      who,
      new Map([
        ['u_logo', await sent(who, 'logo.png', png)],
        ['u_other', await sent(who, 'other.png', png)],
        ['u_audio', await sent(who, 'voice.wav', syntheticWave())],
        ['u_workbook', await sent(who, 'budget.xlsx', fileToEmbed('xlsx', 'Budget'))],
        ['u_letter', await sent(who, 'letter.docx', fileToEmbed('docx', 'Dear reader'))],
        ['u_video', await sent(who, 'clip.mp4', syntheticMovie())],
        ['u_poster', await sent(who, 'poster.png', moviePoster)],
      ]),
    )
  for (const [i, start] of starts.entries())
    ids.set(
      i,
      await created(boss, {
        type: kind,
        title: `Every ${kind} ${i}`,
        in: acme.shared,
        from: await sent(boss, `Every ${i}.${endings[kind]}`, written_[kind](start)),
      }),
    )
  const seen = new Set<string>(),
    fromExcel =
      kind === 'spreadsheet'
        ? await created(boss, {
            type: kind,
            title: 'From Excel',
            in: acme.shared,
            from: await sent(boss, 'From Excel.xlsx', withWhatExcelKnows()),
          })
        : undefined
  return new EveryEdit(
    kind,
    files,
    all.filter((t) => !seen.has(t.edit.edit) && seen.add(t.edit.edit).size > 0),
    missing,
    ids,
    new Map([
      ['a_1', model],
      ['u_2', good(await files.office.settings.me(mia.key)).person.id],
    ]),
    pictures,
    fromExcel,
  )
}
export async function look(who: Caller, id: string): Promise<Look> {
  const reply = await who.do('fetch', { id, what: 'outline' })
  return { request: idIn(reply, 'request'), seen: [idIn(reply, 'seen')], baseRevision: numberIn(reply) }
}
export async function takesBack(who: Caller, changes: readonly string[]): Promise<string | undefined> {
  for (const change of changes) {
    const changeId = who.changeId(),
      back = await patiently(() => who.send('undo', { of: [change], changeId }))
    if (isRefusal(back)) return back.message
    if (back['status'] !== 'done') return `It ${String(back['status'])}`
  }
  return undefined
}
const sheetIn = (text: string): string | undefined => /"(Revenue|Deals|Model)[!"]/.exec(text)?.[1],
  slideIn = (text: string): string | undefined => /"(Slide \d)/.exec(text)?.[1]
const blockIn = (text: string): string | undefined =>
  /"((?:Results, )?(?:paragraph|table|picture|chart) \d|Summary|Outlook)/.exec(text)?.[1]
const deletions: Readonly<Record<Kind, (text: string) => RawEdit | undefined>> = {
  spreadsheet: (text) => {
    const named = sheetIn(text)
    return named === undefined ? undefined : { edit: 'deleteSheet', sheet: named }
  },
  deck: (text) => {
    const slide = slideIn(text)
    return slide === undefined ? undefined : { edit: 'deleteSlides', slides: [slide] }
  },
  document: (text) => {
    const block = blockIn(text)
    return block === undefined ? undefined : { edit: 'deleteBlocks', blocks: [block] }
  },
}
export function withoutItsTarget(kind: Kind, edit: RawEdit): RawEdit | undefined {
  const { comment } = edit
  return typeof comment === 'string'
    ? { edit: 'deleteComment', comment }
    : deletions[kind](JSON.stringify({ ...edit, to: undefined, data: undefined }))
}
export function spoiled(edit: RawEdit, input: Schema.Codec<unknown, unknown>): readonly (readonly [string, RawEdit])[] {
  const { edit: name, ...fields } = edit,
    refuses = (given: object): boolean => Result.isFailure(readAs(input, given))
  const missing = Object.keys(fields).map(
      (field) => [field, Object.fromEntries(Object.entries(fields).filter(([f]) => f !== field))] as const,
    ),
    wrong = Object.keys(fields).map((field) => [field, { ...fields, [field]: { nonsense: true } }] as const)
  return [...missing, ...wrong, ['nonsense', { ...fields, nonsense: 1 }] as const]
    .filter(([, given]) => refuses(given))
    .map(([field, given]) => [field, { ...given, edit: name }])
}
