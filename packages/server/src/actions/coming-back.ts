import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import {
  isRefusal,
  refuse,
  type CameBack,
  type ArtifactKind,
  type FileKind,
  type Place,
  type Refusal,
} from '@office/core'
import { needs, notThere } from '../access/roles.ts'
import { copyThatCame } from '../artifacts/given-copies.ts'
import type { OpenFile } from '../artifacts/open-file.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { paperOf } from '../artifacts/paper.ts'
import { guardFor, save, zonedNow } from '../artifacts/save.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { givenCopy, type GivenCopy } from '../store/given-copy.ts'
import { printOf } from '../store/together/transaction.ts'
import { addressOfFile, addressToReview } from './address.ts'
import { endsSignature } from './confirm.ts'
import { authorOf } from './edit.ts'
import { answered, type Answer, type Call } from './handler.ts'

export const nothingChanged = 'h_nothing'
export interface CameFrom {
  readonly id: string
  readonly revision: number
  readonly copy?: GivenCopy['copy'] | undefined
}
export interface Upload {
  readonly id: string
  readonly path: string
  readonly name: string
}
export interface AsNew {
  readonly becomesNew: readonly string[]
}
interface Origin {
  readonly about: About
  readonly copy: GivenCopy
}

const programs: Readonly<Record<FileKind, string> & Partial<Record<ArtifactKind, string>>> = {
  spreadsheet: 'Excel',
  deck: 'PowerPoint',
  document: 'Word',
}
const ways: Readonly<Record<GivenCopy['copy'], string>> = {
  full: 'complete ("full")',
  clean: 'without comments and notes ("clean")',
  numbers: 'with numbers only ("numbers")',
  refresh: 'to refresh in Excel ("refresh")',
}
const unknown =
  'This file carries the mark of a download that we do not know, or that belongs to a file you cannot open. So it became a new file'

const named = Effect.fn('named')(function* (
  work: Work,
  { id, revision, copy }: CameFrom,
): Effect.fn.Return<Origin | Refusal, Trouble> {
  const about = yield* work.about(id)
  if (isRefusal(about)) return about
  if (needs(about.role, 'editor') !== undefined)
    return refuse(
      'not_allowed',
      `You can open "${about.row.title}" but not change it. Leave out "cameFrom" to make a new file`,
    )
  if (about.row.gone) return refuse('deleted', `"${about.row.title}" is in the bin. Use restore to bring it back first`)
  const all = yield* work.tx.all(givenCopy.ofRevision, { artifact: id, revision }),
    fitting = all.filter((c) => copy === undefined || c.copy === copy),
    [only] = fitting
  if (only === undefined)
    return refuse(
      'not_found',
      `Version ${revision} of "${about.row.title}" was never downloaded${copy === undefined ? '' : ' this way'}, so there is nothing to compare this file with`,
    )
  return fitting.length > 1
    ? refuse(
        'invalid',
        `Version ${revision} was downloaded in several ways: ${fitting.map((c) => ways[c.copy]).join(', ')}. Say in "cameFrom" which "copy" this was`,
      )
    : { about, copy: only }
})
const marked = Effect.fn('marked')(function* (
  work: Work,
  type: ArtifactKind,
  came: Uint8Array,
): Effect.fn.Return<Origin | AsNew, Trouble> {
  const copy = yield* copyThatCame(work, came)
  if (copy === undefined) return { becomesNew: [] }
  const about = copy === 'unknown' ? notThere() : yield* work.about(copy.artifact_id)
  if (copy === 'unknown' || isRefusal(about) || about.role === undefined || about.type.name !== type)
    return { becomesNew: [unknown] }
  const { title, gone } = about.row
  if (gone) return { becomesNew: [`"${title}", which this file came from, is in the bin. So it became a new file`] }
  return needs(about.role, 'editor') === undefined
    ? { about, copy }
    : { becomesNew: [`This file came from "${title}", which you can open but not change. So it became a new file`] }
})
function tells(
  call: Call,
  { row, type }: About,
  its: { readonly change: string; readonly draft?: string; readonly notes: readonly string[] },
): Answer {
  const { origin } = call.desk
  const body = {
    status: 'done',
    change: its.change,
    id: row.id,
    type: type.name,
    revision: row.revision,
    in: row.folder_id ?? row.workspace_id,
    url: addressOfFile(origin, row.id),
    existed: true,
    ...(its.draft === undefined ? {} : { draft: its.draft, reviewUrl: addressToReview(origin, row.id, its.draft) }),
    ...(its.notes.length === 0 ? {} : { notes: its.notes }),
  }
  return answered(body, [{ id: row.id, role: 'editor', ...(its.draft === undefined ? {} : { draft: its.draft }) }])
}
const marksOf = (
  file: OpenFile,
  revision: number,
  artifact: string,
  places: readonly Place[],
  markOf = file.marks(),
): unknown => [
  [
    artifact,
    places.flatMap((place) => {
      const mark = markOf(place)
      return mark === undefined ? [] : [[place, { mark, revision }]]
    }),
  ],
]

const asDraft = Effect.fn('asDraft')(function* (
  work: Work,
  call: Call,
  { about, copy }: Origin,
  told: CameBack,
  cameAs: string,
  notes: readonly string[],
): Effect.fn.Return<Answer | Refusal, Trouble> {
  const { id: artifact, title } = about.row,
    id = work.newDraft,
    program = programs[about.type.name] ?? about.type.name,
    says = `Came back from ${program}`
  yield* work.needed([{ artifact, branch: 'main', how: 'save' }])
  yield* work.tx.tell(draft.add, {
    id,
    request: call.request,
    why: `${says}: ${title}, downloaded as version ${copy.revision}`,
  })
  yield* work.tx.tell(draftFile.cameBack, {
    draft: id,
    artifact,
    began: copy.revision,
    asks: JSON.stringify(told.asks),
    cameAs,
  })
  const branch = yield* work.openNew(artifact, id)
  if (isRefusal(branch)) return branch
  const relied = marksOf(branch.held.file, copy.revision, artifact, told.twins)
  const made = yield* save(work, branch, {
    author: authorOf(call),
    says,
    relied,
    judge: undefined,
    endsSignature: endsSignature(call),
    make: ({ file }, _context, settle) =>
      file.accept(
        told.edits,
        settle,
        guardFor(branch, about.role ?? 'viewer', () => undefined),
        'undo',
      ),
  })
  return isRefusal(made) ? made : tells(call, about, { change: made.id, draft: id, notes })
})
export const comeBack = Effect.fn('comeBack')(function* (
  work: Work,
  call: Call,
  type: ArtifactKind,
  upload: Upload,
  said: CameFrom | undefined,
): Effect.fn.Return<Answer | AsNew | Refusal, Trouble> {
  const { files } = work.world,
    { organisation, who } = work.asking,
    came = yield* files.get(organisation, upload.path),
    from = said === undefined ? yield* marked(work, type, came) : yield* named(work, said)
  if (isRefusal(from) || 'becomesNew' in from) return from
  const { about, copy } = from,
    { row } = about,
    cameAs = printOf(came),
    before = yield* work.tx.one(draft.ofUpload, { artifact: row.id, cameAs })
  if (about.type.name !== type)
    return refuse('invalid', `"${row.title}" is a ${about.type.name}, so a ${type} cannot have come from it`)
  if (before !== undefined)
    return tells(
      call,
      about,
      before.state === 'merged'
        ? {
            change: nothingChanged,
            notes: ['This same file came back before, and what it changed went in then. Nothing was changed now'],
          }
        : { change: nothingChanged, draft: before.id, notes: ['This same file is here already. Its draft waits'] },
    )
  const told = yield* work.apart('comeBack', upload.id, () =>
    Effect.gen(function* () {
      return {
        takes: {
          of: yield* paperOf(work, about, copy.revision),
          gave: yield* files.get(organisation, copy.path),
          came,
          name: upload.name,
          now: yield* zonedNow(work, row.workspace_id),
          who: { person: who?.person_id ?? '', isOwner: about.role === 'owner' },
        },
        revision: copy.revision,
      }
    }),
  )
  if (isRefusal(told)) return told
  const { made } = told
  if (made.edits.length + made.asks.length > 0) return yield* asDraft(work, call, from, made, cameAs, made.notes)
  return tells(call, about, {
    change: nothingChanged,
    notes: [`Nothing in this file was changed since it was downloaded as version ${copy.revision}`, ...made.notes],
  })
})
