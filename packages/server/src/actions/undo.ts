import { actions, atLeast, frozen, isRefusal, refuse, roles, standing, type Change, type Recorded, type Refusal, type Role } from '@office/core'
import { movingThings } from '../access/location.ts'
import { needs, notThere } from '../access/roles.ts'
import { NeedsDraft, type Opened, type Work } from '../artifacts/keeper.ts'
import { guardFor, save, someoneElse, someoneHolds } from '../artifacts/save.ts'
import { change as changes } from '../store/change.ts'
import { folderChange } from '../store/folder-change.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { request } from '../store/request.ts'
import { folders } from '../store/together/folders.ts'
import { freshId } from '../store/together/transaction.ts'
import { addressToReview } from './address.ts'
import { askPerson, confirmNumbers, placedLinks } from './confirm.ts'
import { nothingChanged } from './create.ts'
import { authorOf } from './edit.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'
import { compared, partsOf } from './reviewing.ts'

interface Input { readonly of: readonly string[]; readonly changeId: string }
interface InFile { readonly id: string; readonly file: string; readonly revision: number }
interface InFolder { readonly id: string; readonly workspace: string; readonly revision: number; readonly made: readonly string[] }

const madeBy = (before: readonly { readonly id: string; readonly gone: boolean }[], after: readonly { readonly id: string; readonly kind: string; readonly name: string; readonly gone: boolean }[]): readonly string[] =>
  after.filter((x) => x.kind === 'artifact' && !x.gone && before.find((b) => b.id === x.id)?.gone !== false).map((x) => x.name)

async function undoneAlready(work: Work, ids: readonly string[]): Promise<ReadonlySet<string>> {
  const all = new Map<string, readonly string[]>()
  let asked = ids
  while (asked.length > 0) {
    const found = (await work.tx.all(changes.undoing, { ids: asked })).filter((u) => !all.has(u.id))
    for (const u of found) all.set(u.id, u.undoes)
    asked = found.map((u) => u.id)
  }
  const isUndone = (id: string): boolean => [...all].some(([by, what]) => what.includes(id) && !isUndone(by))
  return new Set(ids.filter(isUndone))
}
async function inFolders(work: Work, found: readonly { readonly id: string; readonly workspace_id: string; readonly revision: number; readonly before: Parameters<typeof madeBy>[0]; readonly after: Parameters<typeof madeBy>[1] }[]): Promise<readonly InFolder[]> {
  const gone = new Set((await work.tx.all(folderChange.undone, { ids: found.map((f) => f.id) })).map((u) => u.undoes))
  return found.filter((f) => !gone.has(f.id)).map((f) => ({ id: f.id, workspace: f.workspace_id, revision: f.revision, made: madeBy(f.before, f.after) }))
}
async function mayOpenAll(work: Work, files: readonly string[]): Promise<boolean> {
  for (const file of new Set(files)) if (isRefusal(await work.about(file))) return false
  return true
}
async function gather(work: Work, of: readonly string[]): Promise<{ readonly files: readonly InFile[]; readonly folders: readonly InFolder[] } | Refusal> {
  const [whole] = of.filter((id) => id.startsWith('q_'))
  if (whole !== undefined) {
    if (of.length > 1) return refuse('invalid', 'Name one request, or several changes')
    const isMine = await work.tx.tell(request.close, { id: whole }) === 1, found = await work.tx.all(changes.ofRequest, { request: whole }), inside = await work.tx.all(folderChange.ofRequest, { request: whole })
    if ((!isMine && found.length + inside.length === 0) || !await mayOpenAll(work, found.map((f) => f.artifact_id))) return notThere()
    const gone = await undoneAlready(work, found.map((f) => f.id))
    return { files: found.filter((f) => !gone.has(f.id)).map((f) => ({ id: f.id, file: f.artifact_id, revision: f.revision })), folders: await inFolders(work, inside) }
  }
  const files = await work.tx.all(changes.find, { ids: of }), inside = await work.tx.all(folderChange.find, { ids: of }), known = new Set([...files, ...inside].map((c) => c.id))
  if (of.some((id) => id.startsWith('k_'))) return refuse('unsupported', 'This changed who has access. Use share to change it back')
  if (of.some((id) => !known.has(id) && id !== nothingChanged) || !await mayOpenAll(work, files.map((f) => f.artifact_id))) return notThere()
  if (files.some((f) => f.branch !== 'main')) return refuse('invalid', 'This change is in a draft. Edit the draft, or close it with merge')
  const gone = await undoneAlready(work, of), [again] = gone
  if (again !== undefined) return refuse('invalid', `${again} was taken back already`)
  const moved = await inFolders(work, inside)
  if (moved.length < inside.length) return refuse('invalid', 'This was taken back already')
  return { files: files.map((f) => ({ id: f.id, file: f.artifact_id, revision: f.revision })), folders: moved }
}
async function rolesFor(work: Work, opened: Opened, change: Change): Promise<Role> {
  if (change.undoes.length === 0) return change.recorded.edits.reduce<Role>((most, e) => { const needs = opened.type.edits.find((x) => x.name === e.edit)?.role ?? 'editor'; return atLeast(most, needs) ? most : needs }, roles[1])
  let most: Role = 'commenter'
  for (const before of await work.tx.all(changes.find, { ids: change.undoes })) {
    await work.reach(opened.held, before.revision - 1)
    const its = opened.held.changeAt(before.revision), needs = its === undefined ? 'editor' : await rolesFor(work, opened, its)
    if (!atLeast(most, needs)) most = needs
  }
  return most
}
const exactly = (change: Change): Recorded => frozen({ edits: change.recorded.undo, undo: change.recorded.edits, touched: change.recorded.touched, results: change.recorded.resultsBefore, resultsBefore: change.recorded.results, moved: change.recorded.moved })

async function takeBack(work: Work, call: Call, asked: InFile, with_: ReadonlySet<string>, inRequest: string): Promise<Change | Refusal> {
  const opened = work.file(asked.file, 'main', 'save')
  if (isRefusal(opened)) return opened
  const { held, role, row } = opened
  if (role === undefined) return notThere()
  if (row.gone) return refuse('deleted', `"${row.title}" is in the bin. Use restore to bring it back first`)
  await work.reach(held, asked.revision - 1)
  const change = held.changeAt(asked.revision)
  if (change === undefined) return notThere()
  const its = await rolesFor(work, opened, change), needs: Role = its === 'commenter' && change.by !== call.who.person_id ? 'editor' : its
  const guard = guardFor(opened, role, (touches) => someoneHolds(held, touches, call.connection) ?? someoneElse(held, touches, asked.revision, (c) => with_.has(c.id)), needs)
  return save(work, opened, {
    author: { ...authorOf(call), request: inRequest, changeId: `${call.changeId}/${asked.id}` }, says: `Took back: ${change.says}`, undoes: [change.id],
    make: (its2, _context, settle) => {
      if (standing(its2.after(asked.revision)).length > 0) return its2.file.accept(change.recorded.undo, settle, guard, 'undo', [change.recorded.resultsBefore])
      for (const e of change.recorded.undo) { const no = guard.allow?.(change.recorded.touched, e.edit, 0); if (no !== undefined) return no }
      const back = exactly(change)
      its2.file.replay(back)
      return back
    },
  })
}
const becomesDraft: ReadonlySet<string> = new Set(['changed_since', 'deleted', 'invalid', 'unsupported'])
async function reviewed(work: Work, call: Call, input: Input, why: Refusal): Promise<Answer | Refusal> {
  const all = await gather(work, input.of), id = freshId('d')
  if (isRefusal(all)) return all
  const byFile = Map.groupBy(all.files, (f) => f.file)
  for (const file of byFile.keys()) { const its = work.file(file, 'main', 'save'); if (isRefusal(its) || needs(its.role, 'editor') !== undefined) return why }
  await work.tx.tell(draft.add, { id, request: call.request, why: 'Took back what others have changed since' })
  for (const [file, undone] of byFile) {
    const main = work.file(file, 'main', 'save'), latest = [...undone].sort((a, b) => b.revision - a.revision)
    if (isRefusal(main)) return main
    await work.reach(main.held, Math.min(...undone.map((u) => u.revision)) - 1)
    await work.tx.tell(draftFile.add, { draft: id, artifact: file, began: latest[0]?.revision ?? main.held.revision })
    const branch = await work.openNew(file, id)
    if (isRefusal(branch)) return branch
    for (const { id: which, revision } of latest) {
      const change = main.held.changeAt(revision)
      if (change === undefined) return notThere()
      const made = await save(work, branch, { author: { ...authorOf(call), changeId: `${call.changeId}/${which}` }, says: `Took back: ${change.says}`, undoes: [change.id], make: (held, _context, settle) => held.file.accept(change.recorded.undo, settle, {}, 'undo', [change.recorded.resultsBefore]) })
      if (isRefusal(made)) return why
    }
  }
  const its = await work.tx.one(draft.one, { id }), parts = its === undefined ? notThere() : await partsOf(work, its), [first] = byFile.keys()
  if (its === undefined || isRefusal(parts) || first === undefined) return why
  return await (await compared(work, call, its, parts)).toReview() ?? toReview(call, first, id)
}
const toReview = (call: Call, file: string, id: string): Answer => ({ body: { status: 'to_review', reviewUrl: addressToReview(call.desk.origin, file, id) }, did: { file, draft: id } })
export const undo = (): Carried => carry(actions.undo, {
  run: async (work, call, input: Input) => {
    if (input.of.every((id) => id === nothingChanged)) return refuse('invalid', 'Nothing was changed, so there is nothing to take back')
    const all = await gather(work, input.of)
    if (isRefusal(all)) return all
    if (all.files.length + all.folders.length === 0) return refuse('invalid', 'There is nothing to take back. It was taken back already, or it changed nothing')
    for (const f of all.files) { const its = work.file(f.file, 'main', 'save'); if (isRefusal(its)) return its }
    const made = all.folders.flatMap((f) => f.made)
    if (made.length > 0) askPerson(call, 'Move these files to the bin, where they stay for 30 days', made.map((name) => ({ name, detail: 'It was made by what is taken back' })), input.of)
    const inRequest = freshId('q'), with_ = new Set(all.files.map((f) => f.id)), done: string[] = []
    await work.tx.tell(request.addClosed, { id: inRequest })
    for (const f of [...all.files].sort((a, b) => (a.file === b.file ? b.revision - a.revision : a.file < b.file ? -1 : 1))) {
      const before = await placedLinks(work, f.file), change = await takeBack(work, call, f, with_, inRequest)
      if (isRefusal(change)) { if (all.folders.length === 0 && becomesDraft.has(change.refused)) throw new NeedsDraft(change); return change }
      done.push(change.id)
      const opened = work.file(f.file, 'main', 'save'), shut = isRefusal(opened) ? opened : await confirmNumbers(work, call, opened, before)
      if (shut !== undefined) return shut
    }
    for (const f of [...all.folders].sort((a, b) => (a.workspace === b.workspace ? b.revision - a.revision : a.workspace < b.workspace ? -1 : 1))) {
      const change = freshId('h'), moved = await movingThings(() => work.tx.one(folders.undo, { workspace: f.workspace, which: f.revision, change, request: inRequest }))
      if (isRefusal(moved)) return moved
      done.push(change)
      work.later(() => { call.desk.folderChanged(call.who.organisation_id, f.workspace) })
    }
    return finished(done.length === 1 ? done[0] ?? inRequest : inRequest)
  },
  asDraft: reviewed,
  again: (_work, call, _input, did) => Promise.resolve(typeof did['draft'] === 'string' && typeof did['file'] === 'string' ? toReview(call, did['file'], did['draft']) : finished(String(did['change']))),
})
const finished = (change: string): Answer => ({ body: { status: 'done', change }, did: { change } })
