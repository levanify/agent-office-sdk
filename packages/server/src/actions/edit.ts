import {
  actions,
  isRefusal,
  OldNumbers,
  refuse,
  type Change,
  type RawEdit,
  type Refusal,
  type Touch,
} from '@office/core'
import { mayChangeDraft, mayOpenDraft, needs, notThere } from '../access/roles.ts'
import { locate, movingThings } from '../access/location.ts'
import { restOf } from '../access/still-stands.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { keptAsTheyAre } from '../artifacts/linked-numbers.ts'
import { partsOfFile, type ReliedOn } from '../artifacts/marks.ts'
import { ChangedByOthers, guardFor, resolvedAt, save, someoneHolds, type Author } from '../artifacts/save.ts'
import { principalFor } from '../artifacts/edit-principal.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { folders } from '../store/together/folders.ts'
import { freshId, printOfContent } from '../store/together/transaction.ts'
import { renaming } from './edit-listing.ts'
import { editsInWords } from './edits-in-words.ts'
import { rightForm } from './takes-in-words.ts'
import { confirmNumbers, endsSignature, placedLinks } from './confirm.ts'
import { editFolders } from './folder-edits.ts'
import { doneBefore, answered, carry, explain, type Answer, type Call, type Carried } from './handler.ts'
import { doneWith, hadOf, type Also } from './showing.ts'

interface Input {
  readonly id: string
  readonly draft?: string | undefined
  readonly baseRevision: number
  readonly exactRevision?: boolean | undefined
  readonly edits: readonly { readonly edit: string; readonly [field: string]: unknown }[]
  readonly changeId: string
  readonly request: string
  readonly seen: readonly string[]
  readonly reliedOn?: readonly string[] | undefined
}

export const authorOf = (call: Call): Author => ({
  via: call.via,
  connection: call.connection,
  request: call.request,
  changeId: call.changeId,
})
async function target(work: Work, call: Call, input: Input): Promise<Opened | Refusal> {
  if (input.draft === undefined) return work.file(input.id, 'main', 'save')
  if (input.draft !== 'new') {
    const its = await work.tx.one(draft.one, { id: input.draft }),
      main = work.file(input.id, 'main', 'save')
    if (isRefusal(main)) return main
    const no = mayOpenDraft(its, main)
    if (no !== undefined || its === undefined) return no ?? notThere()
    const inDraft = await work.tx.one(draftFile.one, { draft: its.id, artifact: input.id })
    if (inDraft === undefined && !its.mine) return notThere()
    const shut = mayChangeDraft(its)
    if (shut !== undefined) return shut
    await work.tx.tell(draft.put, { id: its.id, state: 'private' })
    if (inDraft === undefined) {
      await work.tx.tell(draftFile.add, { draft: its.id, artifact: input.id, began: main.held.revision })
      return work.openNew(input.id, its.id)
    }
    return work.file(input.id, its.id, 'save')
  }
  const main = work.file(input.id, 'main', 'source')
  if (isRefusal(main)) return main
  const no = needs(main.role, 'editor')
  if (no !== undefined) return no
  if (input.baseRevision > main.held.revision) return refuse('invalid', `The file is at version ${main.held.revision}`)
  const id = work.newDraft
  await work.tx.tell(draft.add, { id, request: call.request, why: '' })
  await work.tx.tell(draftFile.add, { draft: id, artifact: input.id, began: input.baseRevision })
  return work.openNew(input.id, id)
}
async function rename(work: Work, call: Call, opened: Opened, raw: RawEdit): Promise<Answer | Refusal> {
  const { edit: _named, ...given } = raw,
    read = renaming.takes.safeParse(given),
    change = freshId('h')
  if (!read.success) return helped(refuse('invalid', explain(read.error, ['title'])), opened, [raw])
  const { title } = read.data
  const no = needs(opened.role, 'editor')
  if (no !== undefined) return no
  const renamed = await movingThings(() =>
    work.tx.one(folders.rename, {
      workspace: opened.row.workspace_id,
      id: opened.row.id,
      name: title,
      base: opened.row.moved_in,
      change,
      request: call.request,
    }),
  )
  if (isRefusal(renamed)) return renamed
  work.later(() => {
    call.desk.folderChanged(call.who.organisation_id, opened.row.workspace_id)
  })
  const body = {
    status: 'done',
    change,
    revision: opened.held.revision,
    changes: [{ place: 'title', was: opened.row.title, text: title, wrote: true }],
    alsoChanged: [],
    errors: [],
  }
  return {
    ...answered(body, [restOf(opened)]),
    marks: [{ file: opened.row.id, revision: opened.held.revision, marks: {}, named: printOfContent(title) }],
  }
}
const shownAtMost = 50
async function alsoChanged(work: Work, call: Call, all: ReliedOn, narrow: ReliedOn): Promise<readonly Also[]> {
  if (all === narrow) return []
  const found = new Map(
    (await call.desk.looks.changed(work, all)).map((m) => [
      `${m.file} ${m.shownAt}`,
      { id: partsOfFile(m.file).artifact, place: m.shownAt },
    ]),
  )
  return [...found.values()].slice(0, shownAtMost)
}
export const edit = (): Carried =>
  carry(actions.edit, {
    wants: (input: Input) =>
      input.id.startsWith('a_')
        ? [
            {
              artifact: input.id,
              branch: 'main',
              how: input.draft === undefined ? ('save' as const) : ('source' as const),
            },
          ]
        : [],
    again: (_work, _call, _input, did) => Promise.resolve(doneBefore(did)),
    run: async (work, call, input) => {
      if (input.exactRevision && (input.draft !== undefined || input.id.startsWith('w_') || input.id.startsWith('f_')))
        return refuse('unsupported', 'Use exactRevision only for main file contents')
      const basis = { request: call.request, seen: input.seen, reliedOn: input.reliedOn },
        asRead = async (): Promise<ReliedOn | Refusal> => {
          const its = await call.desk.looks.relied(work, basis)
          return isRefusal(its) ? its : ((await call.desk.looks.stillFits(work, its, call.request)) ?? its)
        }
      if (input.id.startsWith('w_') || input.id.startsWith('f_')) {
        const at = await locate(work.tx, call.who, input.id, undefined)
        if (isRefusal(at)) return at
        const its = await asRead()
        return isRefusal(its) ? its : editFolders(work, call, at.workspace, input.baseRevision, input.edits)
      }
      const opened = await target(work, call, input)
      if (isRefusal(opened)) return opened
      const { held, role, row } = opened,
        no = needs(role, 'commenter')
      if (no !== undefined || role === undefined) return no ?? notThere()
      if (row.gone) return refuse('deleted', 'This file is in the bin. Use restore to bring it back')
      let manages = false
      for (const request of input.edits) {
        const required = opened.type.edits.find((entry) => entry.name === request.edit)?.role
        if (required === undefined) continue
        if (required === 'owner') manages = true
        const denied = needs(role, required)
        if (denied !== undefined) return denied
      }
      const actor = await principalFor(work, role, call.via, manages, opened)
      if (isRefusal(actor)) return actor
      const [only] = input.edits,
        renames = input.edits.some((e) => e.edit === 'rename')
      if (input.exactRevision && renames) return refuse('unsupported', 'File names are outside the file revision')
      if (input.exactRevision && input.baseRevision !== held.revision)
        return refuse('changed_since', 'Read the current file before applying this edit')
      if (renames && opened.draft !== undefined)
        return refuse('unsupported', 'A draft has no name of its own. Leave "draft" out to rename the file itself')
      if (renames) {
        if (only === undefined || input.edits.length > 1)
          return refuse('invalid', 'Send rename alone, without other edits')
        const its = await asRead(),
          no = isRefusal(its) ? its : await call.desk.looks.renamedSince(work, basis, input.id)
        return no ?? rename(work, call, opened, only)
      }
      const base = input.draft === 'new' ? 0 : input.baseRevision
      if (base > held.revision) return refuse('invalid', `The file is at version ${held.revision}`)
      if (base !== held.revision && input.edits.some((e) => e.edit === 'confirmResults' && e['reviewed'] !== undefined))
        return refuse('changed_since', 'The file changed after you reviewed the numbers. Check the list again')
      if (held.revision - base > 5_000)
        return refuse('changed_since', 'Too much has changed since this version. Read the file again')
      const relied = await asRead()
      if (isRefusal(relied)) return relied
      await work.reach(held, base)
      const began = input.draft === 'new' ? work.file(input.id, 'main', 'source') : undefined
      if (isRefusal(began)) return began
      const shifts = await call.desk.looks.order(
        work,
        basis,
        began?.held ?? held,
        input.baseRevision,
        input.edits,
        role,
      )
      if (isRefusal(shifts)) return shifts
      const links = await placedLinks(work, opened)
      const isSheet = held.file.type === 'spreadsheet'
      const known = isSheet || base === held.revision ? undefined : await call.desk.looks.seenEdits(work, basis, held)
      const isOwn = (change: Change): boolean =>
        change.requestId === call.request &&
        change.via === call.via &&
        (isSheet || known?.has(change.revision) === true)
      const conflicts = () => new ChangedByOthers(held, base, isOwn, call.request)
      let others = conflicts()
      const guard = {
        ...actor,
        ...guardFor(opened, role, (touches) => {
          others.meets(touches)
          return someoneHolds(held, touches, call.connection)
        }),
      }
      const judge = (touches: readonly Touch[]): Refusal | undefined => {
        others.meets(touches)
        return someoneHolds(held, touches, call.connection) ?? others.refusal
      }
      const wide =
          input.reliedOn === undefined ? relied : await call.desk.looks.relied(work, { ...basis, reliedOn: undefined }),
        also = isRefusal(wide) ? [] : await alsoChanged(work, call, wide, relied),
        had = hadOf(call, opened, isRefusal(wide) ? relied : wide)
      const old = new OldNumbers(input.edits, (id) => work.opened(id)?.row.title)
      const change = await save(work, opened, {
        author: authorOf(call),
        says: () => `${editsInWords(input.edits)}${old.saidBy(call.who.person)}`,
        principal: guard.principal,
        makesAgain: old.isAsked || manages,
        ...(opened.draft === undefined ? {} : { relied: [...relied].map(([file, places]) => [file, [...places]]) }),
        judge,
        endsSignature: endsSignature(call),
        make: (its, given, settle) =>
          old.through({ ...given, baseRevision: base }, (edits, context) => {
            if (base === its.revision) return its.file.request(edits, context, settle, guard)
            const stored = resolvedAt(its, base, edits, context, settle, actor)
            if ('refusal' in stored) return stored
            others = conflicts()
            const tried = its.file.accept(stored.edits, settle, guard)
            if ('refusal' in tried && tried.refusal.refused === 'changed_since') others.meets(stored.touched)
            const no = others.refusal
            if (no !== undefined && !('refusal' in tried)) its.file.takeBack(tried)
            return no ?? tried
          }),
      })
      if (isRefusal(change)) return helped(change, opened, input.edits)
      if (call.via === 'agent' && old.items.length > 0)
        call.confirmations.ask({
          says: `Let numbers stand in "${row.title}" that are out of date or may be old`,
          items: old.items,
          belongsTo: row.id,
          rests: [restOf(opened)],
        })
      const shut = opened.draft === undefined ? await confirmNumbers(work, call, opened, links) : undefined
      if (shut !== undefined) return shut
      const asksAll = input.edits.some((e) => e.edit === 'updateLinks' && e['links'] === 'all')
      return doneWith(
        work,
        [{ opened, changes: [change], had }],
        {
          status: 'done',
          change: change.id,
          revision: change.revision,
          ...(opened.draft === undefined ? {} : { draft: opened.draft.draft_id }),
          alsoChanged: also,
        },
        {
          notes: [
            ...(began === undefined ? shifts() : []),
            ...held.file.leftAsItWas(input.edits),
            ...(asksAll
              ? await keptAsTheyAre(
                  work,
                  { id: row.id, draft: opened.draft?.draft_id },
                  held.file.links(),
                  authorOf(call),
                )
              : []),
          ],
          files: also.map((a) => a.id),
        },
      )
    },
  })
function helped(refusal: Refusal, opened: Opened, edits: readonly RawEdit[]): Refusal {
  if (refusal.refused !== 'invalid') return refusal
  const at = Number(/^Edit (\d+):/.exec(refusal.message)?.[1] ?? 1) - 1,
    name = edits[at]?.edit,
    right = opened.type.edits.find((e) => e.name === name)
  if (right === undefined)
    return refuse(
      'invalid',
      `${refusal.message}. The edits are: ${opened.type.edits
        .filter((e) => e.isSaid)
        .map((e) => e.name)
        .join(', ')}`,
    )
  const { edit: _name, ...given } = edits[at] ?? { edit: '' },
    form = right.input.safeParse(given).success ? undefined : rightForm(right.input, refusal.message)
  return refuse(
    'invalid',
    `${refusal.message}. ${form === undefined ? '' : `Here ${form}. `}The right form is like ${JSON.stringify(right.example)}`,
  )
}
