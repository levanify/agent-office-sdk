import { actions, isRefusal, refuse, type Change, type RawEdit, type Refusal, type Touch } from '@office/core'
import { mayChangeDraft, mayOpenDraft, needs, notThere } from '../access/roles.ts'
import { movingThings } from '../access/location.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { keptAsTheyAre } from '../artifacts/linked-numbers.ts'
import { partsOfFile, type ReliedOn } from '../artifacts/marks.ts'
import { ChangedByOthers, guardFor, resolvedAt, save, someoneHolds, type Author } from '../artifacts/save.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { folders } from '../store/together/folders.ts'
import { freshId } from '../store/together/transaction.ts'
import { renaming } from './edit-listing.ts'
import { editsInWords } from './edits-in-words.ts'
import { rightForm } from './takes-in-words.ts'
import { confirmNumbers, placedLinks } from './confirm.ts'
import { editFolders } from './folder-edits.ts'
import { carry, type Answer, type Call, type Did, type Carried } from './handler.ts'
import { doneBefore, doneWith, hadOf, type Also } from './showing.ts'

interface Input { readonly id: string; readonly draft?: string | undefined; readonly baseRevision: number; readonly edits: readonly { readonly edit: string; readonly [field: string]: unknown }[]; readonly changeId: string; readonly request: string; readonly seen: readonly string[]; readonly reliedOn?: readonly string[] | undefined }

export const authorOf = (call: Call): Author => ({ via: call.via, connection: call.connection, request: call.request, changeId: call.changeId })
const isOwn = (call: Call, change: Change): boolean => change.requestId === call.request && change.via === call.via
async function target(work: Work, call: Call, input: Input): Promise<Opened | Refusal> {
  if (input.draft === undefined) return work.file(input.id, 'main', 'save')
  if (input.draft !== 'new') {
    const its = await work.tx.one(draft.one, { id: input.draft }), main = work.file(input.id, 'main', 'save')
    if (isRefusal(main)) return main
    const no = mayOpenDraft(its, main)
    if (no !== undefined || its === undefined) return no ?? notThere()
    const inDraft = await work.tx.one(draftFile.one, { draft: its.id, artifact: input.id })
    if (inDraft === undefined && !its.mine) return notThere()
    const shut = mayChangeDraft(its)
    if (shut !== undefined) return shut
    await work.tx.tell(draft.put, { id: its.id, state: 'private' })
    if (inDraft === undefined) { await work.tx.tell(draftFile.add, { draft: its.id, artifact: input.id, began: main.held.revision }); return work.openNew(input.id, its.id) }
    return work.file(input.id, its.id, 'save')
  }
  const main = work.file(input.id, 'main', 'source')
  if (isRefusal(main)) return main
  const no = needs(main.role, 'editor')
  if (no !== undefined) return no
  if (input.baseRevision > main.held.revision) return refuse('invalid', `The file is at version ${main.held.revision}`)
  const id = freshId('d')
  await work.tx.tell(draft.add, { id, request: call.request, why: '' })
  await work.tx.tell(draftFile.add, { draft: id, artifact: input.id, began: input.baseRevision })
  return work.openNew(input.id, id)
}
async function rename(work: Work, call: Call, opened: Opened, raw: RawEdit): Promise<Answer | Refusal> {
  const { edit: _named, ...given } = raw, read = renaming.takes.safeParse(given), change = freshId('h')
  if (!read.success) return refuse('invalid', 'rename takes a "title" of 1 to 255 characters, and nothing else')
  const { title } = read.data
  const no = needs(opened.role, 'editor')
  if (no !== undefined) return no
  const renamed = await movingThings(() => work.tx.one(folders.rename, { workspace: opened.row.workspace_id, id: opened.row.id, name: title, base: opened.row.moved_in, change, request: call.request }))
  if (isRefusal(renamed)) return renamed
  work.later(() => { call.desk.folderChanged(call.who.organisation_id, opened.row.workspace_id) })
  const body = { status: 'done', change, revision: opened.held.revision, changes: [{ place: 'title', was: opened.row.title, text: title, wrote: true }], alsoChanged: [], errors: [] }
  return { body, did: { file: opened.row.id, body } }
}
const shownAtMost = 50
async function alsoChanged(work: Work, call: Call, all: ReliedOn, narrow: ReliedOn): Promise<readonly Also[]> {
  if (all === narrow) return []
  const found = new Map((await call.desk.looks.changed(work, all)).map((m) => [`${m.file} ${m.shownAt}`, { id: partsOfFile(m.file).artifact, place: m.shownAt }]))
  return [...found.values()].slice(0, shownAtMost)
}
export const edit = (): Carried => carry(actions.edit, {
  wants: (input: Input) => (input.id.startsWith('a_') ? [{ artifact: input.id, branch: 'main', how: input.draft === undefined ? 'save' as const : 'source' as const }] : []),
  run: async (work, call, input) => {
    if (input.id.startsWith('w_')) return editFolders(work, call, input.id, input.baseRevision, input.edits)
    const opened = await target(work, call, input)
    if (isRefusal(opened)) return opened
    const { held, role, row } = opened, no = needs(role, 'commenter')
    if (no !== undefined || role === undefined) return no ?? notThere()
    if (row.gone) return refuse('deleted', 'This file is in the bin. Use restore to bring it back')
    const [only] = input.edits, renames = input.edits.some((e) => e.edit === 'rename')
    if (renames && opened.draft !== undefined) return refuse('unsupported', 'A draft has no name of its own. Leave "draft" out to rename the file itself')
    if (renames) return only !== undefined && input.edits.length === 1 ? rename(work, call, opened, only) : refuse('invalid', 'Send rename alone, without other edits')
    const base = input.draft === 'new' ? 0 : input.baseRevision
    if (base > held.revision) return refuse('invalid', `The file is at version ${held.revision}`)
    if (held.revision - base > 5_000) return refuse('changed_since', 'Too much has changed since this version. Read the file again')
    const basis = { request: call.request, seen: input.seen, reliedOn: input.reliedOn }, relied = await call.desk.looks.relied(work, basis)
    if (isRefusal(relied)) return relied
    const stale = await call.desk.looks.stillFits(work, relied, call.request)
    if (stale !== undefined) return stale
    await work.reach(held, base)
    const links = await placedLinks(work, opened)
    let others = new ChangedByOthers(held, base, (c) => isOwn(call, c))
    const guard = guardFor(opened, role, (touches) => { others.meets(touches); return someoneHolds(held, touches, call.connection) })
    const judge = (touches: readonly Touch[]): Refusal | undefined => { others.meets(touches); return someoneHolds(held, touches, call.connection) ?? others.refusal }
    const wide = input.reliedOn === undefined ? relied : await call.desk.looks.relied(work, { ...basis, reliedOn: undefined }), also = isRefusal(wide) ? [] : await alsoChanged(work, call, wide, relied), had = hadOf(call, opened, isRefusal(wide) ? relied : wide)
    const change = await save(work, opened, {
      author: authorOf(call), says: editsInWords(input.edits), ...(opened.draft === undefined ? {} : { relied: [...relied].map(([file, places]) => [file, [...places]]) }),
      judge,
      make: (its, context, settle) => {
        if (base === its.revision) return its.file.request(input.edits, context, settle, guard)
        const stored = resolvedAt(its, base, input.edits, context, settle)
        if ('refusal' in stored) return stored
        others = new ChangedByOthers(held, base, (c) => isOwn(call, c))
        const tried = its.file.accept(stored, settle, guard), no = others.refusal
        if (no !== undefined && !('refusal' in tried)) its.file.takeBack(tried)
        return no ?? tried
      },
    })
    if (isRefusal(change)) return helped(change, opened, input.edits)
    const shut = opened.draft === undefined ? await confirmNumbers(work, call, opened, links) : undefined
    if (shut !== undefined) return shut
    const asksAll = input.edits.some((e) => e.edit === 'updateLinks' && e['links'] === 'all')
    return doneWith(work, [{ opened, changes: [change], had }], { status: 'done', change: change.id, revision: change.revision, ...(opened.draft === undefined ? {} : { draft: opened.draft.draft_id }), alsoChanged: also }, { file: row.id, branch: held.key.branch }, asksAll ? await keptAsTheyAre(work, held.file.links()) : [])
  },
  again: (work, _call, _input, did) => Promise.resolve(again(work, did)),
})
function helped(refusal: Refusal, opened: Opened, edits: readonly RawEdit[]): Refusal {
  if (refusal.refused !== 'invalid') return refusal
  const at = Number(/^Edit (\d+):/.exec(refusal.message)?.[1] ?? 1) - 1, name = edits[at]?.edit, right = opened.type.edits.find((e) => e.name === name)
  if (right === undefined) return refuse('invalid', `${refusal.message}. The edits are: ${opened.type.edits.map((e) => e.name).join(', ')}`)
  const { edit: _name, ...given } = edits[at] ?? { edit: '' }, form = right.input.safeParse(given).success ? undefined : rightForm(right.input, refusal.message)
  return refuse('invalid', `${refusal.message}. ${form === undefined ? '' : `Here ${form}. `}The right form is like ${JSON.stringify({ edit: right.name, ...(typeof right.example === 'object' ? right.example : {}) })}`)
}
function again(work: Work, did: Did): Answer | Refusal {
  const its = typeof did['file'] === 'string' ? work.file(did['file'], typeof did['branch'] === 'string' ? did['branch'] : 'main') : undefined
  return isRefusal(its) ? its : doneBefore(did)
}
