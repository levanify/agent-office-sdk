import { actions, atLeast, isRefusal, refuse, type Change, type RawEdit, type Refusal } from '@office/core'
import { needs, notThere } from '../access/roles.ts'
import { movingThings } from '../access/location.ts'
import type { About, Opened, Work } from '../artifacts/keeper.ts'
import { partsOfFile, type ReliedOn } from '../artifacts/marks.ts'
import { guardFor, resolvedAt, save, someoneElse, someoneHolds, type Author } from '../artifacts/save.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { job } from '../store/job.ts'
import { folders } from '../store/together/folders.ts'
import { freshId } from '../store/together/transaction.ts'
import { confirmNumbers, placedLinks } from './confirm.ts'
import { editFolders } from './folder-edits.ts'
import { carry, type Answer, type Call, type Did, type Carried } from './handler.ts'
import { editAnswer } from './showing.ts'

interface Input { readonly id: string; readonly draft?: string | undefined; readonly baseRevision: number; readonly edits: readonly { readonly edit: string; readonly [field: string]: unknown }[]; readonly changeId: string; readonly request: string; readonly seen: readonly string[]; readonly reliedOn?: readonly string[] | undefined }

export const authorOf = (call: Call): Author => ({ via: call.via, connection: call.connection, request: call.request, changeId: call.changeId })
export function mayOpenDraft(its: { readonly mine: boolean; readonly state: string } | undefined, opened: About): Refusal | undefined {
  if (its === undefined || (!its.mine && (its.state === 'private' || its.state === 'closed')) || opened.role === undefined || !atLeast(opened.role, 'editor')) return notThere()
  return undefined
}
const isOwn = (call: Call, change: Change): boolean => change.by === call.who.person_id && (change.session === call.connection || (call.via === 'web' && change.session.split(':')[0] === call.who.session_id))
async function target(work: Work, call: Call, input: Input): Promise<Opened | Refusal> {
  if (input.draft === undefined) return work.file(input.id, 'main', 'save')
  if (input.draft !== 'new') {
    const its = await work.tx.one(draft.one, { id: input.draft }), main = work.file(input.id, 'main', 'save')
    if (isRefusal(main)) return main
    const no = mayOpenDraft(its, main)
    if (no !== undefined || its === undefined) return no ?? notThere()
    if (its.state === 'merged' || its.state === 'closed') return refuse('invalid', `This draft was ${its.state}`)
    if (!its.mine) return refuse('not_allowed', 'Only its author can change a draft')
    await work.tx.tell(draft.put, { id: its.id, state: 'private' })
    if (await work.tx.one(draftFile.one, { draft: its.id, artifact: input.id }) === undefined) { await work.tx.tell(draftFile.add, { draft: its.id, artifact: input.id, began: main.held.revision }); return work.openNew(input.id, its.id) }
    return work.file(input.id, its.id, 'save')
  }
  const main = work.file(input.id, 'main', 'source')
  if (isRefusal(main)) return main
  const no = needs(main.role, 'editor')
  if (no !== undefined) return no
  if (input.baseRevision > main.held.revision) return refuse('invalid', `The file is at version ${main.held.revision}`)
  const id = freshId('d')
  await work.tx.tell(draft.add, { id, request: call.request, why: '' })
  await work.tx.tell(job.care, { id: freshId('j'), what: 'close old drafts', about: '', seconds: 30 * 86_400 })
  await work.tx.tell(draftFile.add, { draft: id, artifact: input.id, began: input.baseRevision })
  return work.openNew(input.id, id)
}
async function rename(work: Work, call: Call, opened: Opened, raw: RawEdit): Promise<Answer | Refusal> {
  const title = raw['title'], change = freshId('h')
  if (typeof title !== 'string' || title.trim() === '' || title.length > 255) return refuse('invalid', 'rename takes a "title" of 1 to 255 characters')
  const no = needs(opened.role, 'editor')
  if (no !== undefined) return no
  const done = await movingThings(() => work.tx.one(folders.rename, { workspace: opened.row.workspace_id, id: opened.row.id, name: title, base: opened.row.moved_in, change, request: call.request }))
  if (isRefusal(done)) return done
  work.later(() => { call.desk.folderChanged(call.who.organisation_id, opened.row.workspace_id) })
  return { body: { status: 'done', change, revision: opened.held.revision, moved: 0, changes: [{ place: 'title', text: title }], alsoChanged: [], errors: [] }, did: { change, file: opened.row.id, branch: 'main', revision: 0 } }
}
async function alsoChanged(work: Work, call: Call, all: ReliedOn, narrow: ReliedOn): Promise<readonly { readonly id: string; readonly place: string }[]> {
  if (all === narrow) return []
  return (await call.desk.looks.changed(work, all, 50)).map((m) => ({ id: partsOfFile(m.file).artifact, place: m.shownAt }))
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
    const [only] = input.edits
    if (input.edits.some((e) => e.edit === 'rename')) return only !== undefined && input.edits.length === 1 ? rename(work, call, opened, only) : refuse('invalid', 'Send rename alone, without other edits')
    const base = input.draft === 'new' ? 0 : input.baseRevision
    if (base > held.revision) return refuse('invalid', `The file is at version ${held.revision}`)
    if (held.revision - base > 5_000) return refuse('changed_since', 'Too much has changed since this version. Read the file again')
    const basis = { request: call.request, seen: input.seen, reliedOn: input.reliedOn }, relied = await call.desk.looks.relied(work, basis)
    if (isRefusal(relied)) return relied
    const stale = await call.desk.looks.stillFits(work, relied)
    if (stale !== undefined) return stale
    await work.reach(held, base)
    const links = await placedLinks(work, row.id)
    const guard = guardFor(opened, role, (touches) => someoneHolds(held, touches, call.connection) ?? someoneElse(held, touches, base, (c) => isOwn(call, c)))
    const wide = input.reliedOn === undefined ? relied : await call.desk.looks.relied(work, { ...basis, reliedOn: undefined }), also = isRefusal(wide) ? [] : await alsoChanged(work, call, wide, relied)
    const change = await save(work, opened, {
      author: authorOf(call), says: input.edits.slice(0, 3).map((e) => e.edit).join(', '), ...(opened.draft === undefined ? {} : { relied: [...relied].map(([file, places]) => [file, [...places]]) }),
      make: (its, context, settle) => {
        if (base === its.revision) return its.file.request(input.edits, context, settle, guard)
        const stored = resolvedAt(its, base, input.edits, context, settle)
        return 'refusal' in stored ? stored : its.file.accept(stored, settle, guard)
      },
    })
    if (isRefusal(change)) return helped(change, opened, input.edits)
    const shut = opened.draft === undefined ? await confirmNumbers(work, call, opened, links) : undefined
    if (shut !== undefined) return shut
    return editAnswer(work, opened, change, relied, also)
  },
  again: async (work, _call, _input, did) => again(work, did),
})
function helped(refusal: Refusal, opened: Opened, edits: readonly RawEdit[]): Refusal {
  if (refusal.refused !== 'invalid') return refusal
  const at = Number(/^Edit (\d+):/.exec(refusal.message)?.[1] ?? 1) - 1, name = edits[at]?.edit, right = opened.type.edits.find((e) => e.name === name)
  return right === undefined ? refuse('invalid', `${refusal.message}. The edits are: ${opened.type.edits.map((e) => e.name).join(', ')}`) : refuse('invalid', `${refusal.message}. The right form is like ${JSON.stringify({ edit: right.name, ...(typeof right.example === 'object' ? right.example : {}) })}`)
}
export async function changeAgain(work: Work, did: Did): Promise<{ readonly opened: Opened; readonly change: Change } | Refusal> {
  const { file, branch, revision } = did
  if (typeof file !== 'string' || typeof branch !== 'string' || typeof revision !== 'number') return refuse('invalid', 'This was done already')
  const opened = work.file(file, branch)
  if (isRefusal(opened)) return opened
  await work.reach(opened.held, revision - 1)
  const change = opened.held.changeAt(revision)
  return change === undefined ? refuse('invalid', 'This was done already') : { opened, change }
}
async function again(work: Work, did: Did): Promise<Answer | Refusal> {
  if (did['revision'] === 0 && typeof did['change'] === 'string') { const its = work.file(String(did['file'])); return isRefusal(its) ? its : { body: { status: 'done', change: did['change'], revision: its.held.revision, moved: 0, changes: [], alsoChanged: [], errors: [] } } }
  if (did['revision'] === undefined) return { body: { status: 'done', change: did['change'], moved: 0, changes: [], alsoChanged: [], errors: [], ...(typeof did['workspaceRevision'] === 'number' ? { revision: did['workspaceRevision'] } : {}) } }
  const found = await changeAgain(work, did)
  return isRefusal(found) ? found : editAnswer(work, found.opened, found.change, undefined, [])
}
