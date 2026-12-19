import { isRefusal, type RawEdit, type Refusal } from '@office/core'
import { writeDeck, openSnapshot as openDeck } from '@office/deck'
import { openSnapshot as openDocument, writeDocument } from '@office/doc'
import type { Reply } from '@office/server'
import { z } from 'zod'
import { written } from '../../../sheet/src/file/made-file.ts'
import { openSnapshot as openSheet } from '../../../sheet/src/file/snapshot.ts'
import { trialsOfDecks, trialsOfDocuments, trialsOfSheets, type Trial } from '../contracts/every-edit.ts'
import { sent, type Files } from './changed-in-office.ts'
import { good, idIn, listIn, numberIn, type Caller } from './test-office.ts'

export type Kind = 'spreadsheet' | 'deck' | 'document'
const trials = { spreadsheet: trialsOfSheets, deck: trialsOfDecks, document: trialsOfDocuments } as const, endings = { spreadsheet: 'xlsx', deck: 'pptx', document: 'docx' } as const
const written_ = { spreadsheet: (s: Uint8Array) => written(openSheet(s)).bytes, deck: (s: Uint8Array) => writeDeck(openDeck(s)).bytes, document: (s: Uint8Array) => writeDocument(openDocument(s), { copy: 'full' }).bytes } as const
const png = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==', 'base64')), RawEdits = z.array(z.looseObject({ edit: z.string() }))

export interface Look { readonly request: string; readonly seen: readonly string[]; readonly baseRevision: number }
export interface Ready { readonly id: string; readonly edit: RawEdit; readonly done: readonly string[] }
export class EveryEdit {
  readonly #files: Files
  readonly #ids: ReadonlyMap<number, string>
  readonly #names: ReadonlyMap<string, string>
  readonly trials: readonly Trial[]
  readonly missing: readonly string[]
  constructor(files: Files, all: readonly Trial[], missing: readonly string[], ids: ReadonlyMap<number, string>, names: ReadonlyMap<string, string>) { this.#files = files; this.trials = all; this.missing = missing; this.#ids = ids; this.#names = names }
  #here(edits: readonly RawEdit[], comment: string | undefined): readonly RawEdit[] {
    const text = [...this.#names].reduce((now, [from, to]) => now.replaceAll(`"${from}"`, `"${to}"`), JSON.stringify(edits))
    return RawEdits.parse(JSON.parse(text)).map((e) => (comment !== undefined && 'comment' in e ? { ...e, comment } : e))
  }
  async ready(trial: Trial): Promise<Ready> {
    const { mia } = this.#files, id = this.#ids.get(trial.start) ?? '', done: string[] = []
    if (trial.before.length > 0) done.push(idIn(await mia.edit(id, this.#here(trial.before, undefined)), 'change'))
    const comment = 'comment' in trial.edit ? listIn(await mia.do('fetch', { id, what: 'comments' }), 'comments', z.looseObject({ id: z.string() })).at(-1)?.id : undefined, [edit = trial.edit] = this.#here([trial.edit], comment)
    return { id, edit, done }
  }
}
export async function everyEditOf(files: Files, kind: Kind): Promise<EveryEdit> {
  const { boss, acme } = files, { starts, all, missing } = trials[kind](), ids = new Map<number, string>(), model = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Source', in: acme.shared }))
  await boss.edit(model, [{ edit: 'addSheet', name: 'Model' }, { edit: 'setCells', at: 'Model!C12', values: [[48.2]] }])
  const names = new Map([['a_1', model], ['u_logo', await sent(boss, 'logo.png', png)], ['u_other', await sent(boss, 'other.png', png)]])
  for (const [i, start] of starts.entries()) ids.set(i, idIn(await boss.do('create', { type: kind, title: `Every ${kind} ${i}`, in: acme.shared, from: await sent(boss, `Every ${i}.${endings[kind]}`, written_[kind](start)) })))
  const seen = new Set<string>()
  return new EveryEdit(files, all.filter((t) => !seen.has(t.edit.edit) && seen.add(t.edit.edit).size > 0), missing, ids, names)
}
export async function look(who: Caller, id: string): Promise<Look> { const reply = await who.do('fetch', { id, what: 'outline' }); return { request: idIn(reply, 'request'), seen: [idIn(reply, 'seen')], baseRevision: numberIn(reply) } }
export const asks = (who: Caller, id: string, basis: Look, edit: RawEdit, changeId = who.changeId()): Promise<Reply | Refusal> => who.send('edit', { id, ...basis, edits: [edit], changeId })
export async function takesBack(who: Caller, changes: readonly string[]): Promise<string | undefined> {
  for (const change of changes) { const back = await who.send('undo', { of: [change], changeId: who.changeId() }); if (isRefusal(back)) return back.message; if (back['status'] !== 'done') return `It ${String(back['status'])}` }
  return undefined
}
const sheetIn = (text: string): string | undefined => /"(Revenue|Deals|Model)[!"]/.exec(text)?.[1], slideIn = (text: string): string | undefined => /"(Slide \d)/.exec(text)?.[1]
const blockIn = (text: string): string | undefined => /"((?:Results, )?(?:paragraph|table|picture|chart) \d|Summary|Outlook)/.exec(text)?.[1]
const deletions: Readonly<Record<Kind, (text: string) => RawEdit | undefined>> = {
  spreadsheet: (text) => { const sheet = sheetIn(text); return sheet === undefined ? undefined : { edit: 'deleteSheet', sheet, linksMayGo: true } },
  deck: (text) => { const slide = slideIn(text); return slide === undefined ? undefined : { edit: 'deleteSlides', slides: [slide] } },
  document: (text) => { const block = blockIn(text); return block === undefined ? undefined : { edit: 'deleteBlocks', blocks: [block] } },
}
export function withoutItsTarget(kind: Kind, edit: RawEdit): RawEdit | undefined {
  const { comment } = edit
  return typeof comment === 'string' ? { edit: 'deleteComment', comment } : deletions[kind](JSON.stringify({ ...edit, to: undefined, data: undefined }))
}
export const answered = (reply: Reply | Refusal): string => (isRefusal(reply) ? `refused, ${reply.refused}: ${reply.message}` : String(reply['status']))
export const isDone = (reply: Reply | Refusal): reply is Reply => !isRefusal(reply) && good(reply)['status'] === 'done'
