import type { Trouble } from '../artifacts/trouble.ts'
import { giving, readAs, isRefusal, refuse, type actions, type Refusal } from '@office/core'
import { packFiles } from '@office/ooxml'
import { Effect, Result, Schema } from 'effect'
import { needs, notThere, rankOf } from '../access/roles.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { shownPaper } from '../artifacts/link-states.ts'
import { notCurrentLinks } from '../artifacts/linked-numbers.ts'
import type { MergeFiles } from '../artifacts/merge-files.ts'
import { distinctNames, safeName } from '../artifacts/recipient-names.ts'
import { whyNotGiven } from '../artifacts/sound-file.ts'
import { export_ } from '../store/export.ts'
import { sent } from '../store/sent.ts'
import { freshId, freshKey, printOf, printOfContent } from '../store/together/transaction.ts'
import { doubtOf } from './download-warnings.ts'
import { authorOf } from './edit.ts'
import type { Answer, Call } from './handler.ts'

type Input = typeof actions.download.input.Type
type Job = NonNullable<Input['mergeJob']>
type Merge = Extract<Job, { readonly action: 'document.mailMerge' }>
const group = 25,
  most = 48 * 1024 * 1024
const Finished = Schema.Struct({
  export: Schema.String,
  revision: Schema.Finite,
  output: giving({}),
  doubts: giving({}),
})
function validMerge(input: Input): boolean {
  return (
    input.format === 'office' &&
    !input.toRefresh &&
    !input.numbersOnly &&
    [
      input.pdfJob,
      input.draft,
      input.after,
      input.revision,
      input.width,
      input.slides,
      input.place,
      input.delimited,
    ].every((option) => option === undefined)
  )
}
const cancelled = Effect.fn('cancelled')(function* (
  work: Work,
  key: { readonly app: string; readonly changeId: string },
): Effect.fn.Return<Answer, Trouble> {
  const before = yield* work.tx.one(sent.one, key),
    finished = readAs(Finished, before?.did)
  if (Result.isSuccess(finished)) yield* work.tx.tell(export_.end, { id: finished.success.export })
  yield* work.tx.tell(sent.drop, key)
  yield* work.tx.tell(sent.add, { ...key, request: null, print: '', did: JSON.stringify({ cancelled: true }) })
  return { body: { status: 'cancelled' } }
})
const made = Effect.fn('made')(function* (
  work: Work,
  about: About,
  job: Merge,
  print: string,
): Effect.fn.Return<MergeFiles | Refusal, Trouble> {
  const { row } = about,
    files: MergeFiles['files'][number][] = [],
    refused: MergeFiles['refused'][number][] = [],
    faults: MergeFiles['faults'][number][] = []
  let links: MergeFiles['links'] = [],
    notCurrent: MergeFiles['notCurrent'] = []
  for (let from = 0; from < job.recipients.length; from += group) {
    const part = yield* work.apart('mergeFiles', `${print} ${from}`, () =>
      Effect.gen(function* () {
        return {
          takes: {
            of: { ...(yield* shownPaper(work, about, row.revision)), title: row.title },
            first: from + 1,
            recipients: job.recipients.slice(from, from + group),
            room: files.reduce((room, file) => room - file.bytes.length, most),
          },
          revision: row.revision,
        }
      }),
    )
    if (isRefusal(part)) return part
    files.push(...part.made.files)
    refused.push(...part.made.refused)
    faults.push(...part.made.faults)
    links = part.made.links
    if (part.made.files.length > 0) notCurrent = part.made.notCurrent
  }
  return { files, refused, faults, links, notCurrent }
})
export const mergeDownload = Effect.fn('mergeDownload')(function* (
  work: Work,
  call: Call,
  input: Input,
  job: Job,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  if (!validMerge(input)) return refuse('invalid', 'Merge recipients with format office and no other export option')
  const about = yield* work.about(input.id)
  if (isRefusal(about)) return about
  const { row, role } = about,
    { who } = call,
    key = { app: who.app, changeId: `merge ${who.generation} ${job.requestId}` }
  if (role === undefined) return notThere()
  const no = needs(role, 'editor')
  if (no !== undefined) return no
  if (row.gone) return refuse('deleted', 'This file is in the bin')
  if (row.type !== 'document') return refuse('invalid', 'Only a document can be merged')
  if (job.action === 'document.cancelMerge') return yield* cancelled(work, key)
  const print = printOfContent({ id: row.id, job }),
    before = yield* work.tx.one(sent.one, key),
    secret = freshKey('ek')
  const answer = (
    id: string,
    ends: Date,
    { revision, output, doubts }: Omit<typeof Finished.Encoded, 'export'>,
  ): Answer => ({
    body: {
      status: 'ready',
      url: `${call.desk.origin}/v1/downloads/${id}?key=${secret}`,
      expires: ends.toISOString(),
      copy: 'clean',
      revision,
      ...doubts,
      mergeOutput: output,
    },
  })
  if (before !== undefined) {
    const finished = readAs(Finished, before.did)
    if (Result.isFailure(finished)) return refuse('invalid', 'This merge was cancelled. Choose a new requestId')
    if (before.print !== print) return refuse('invalid', 'This requestId was used for another merge. Choose a new one')
    const { export: id } = finished.success,
      renewed = yield* work.tx.one(export_.renew, { id, print: printOf(secret) })
    if (renewed !== undefined) return answer(id, renewed.ends_at, finished.success)
    yield* work.tx.tell(sent.drop, key)
  }
  if (row.revision !== job.revision) return refuse('changed_since', `The template is at version ${row.revision}`)
  const merged = yield* made(work, about, job, print)
  if (isRefusal(merged)) return merged
  const { files, refused, links, notCurrent } = merged
  if (files.length === 0)
    return refuse(
      'invalid',
      `No recipient could be filled. ${refused
        .slice(0, 5)
        .map((r) => `Row ${r.row}: ${r.message}`)
        .join('. ')}`,
    )
  const damaged = yield* whyNotGiven(work, about, { copy: 'clean', revision: row.revision, faults: merged.faults })
  if (damaged !== undefined) return damaged
  const linked = yield* notCurrentLinks(
      work,
      { id: row.id, draft: undefined, older: undefined },
      links,
      authorOf(call),
    ),
    old = [...linked.moved, ...notCurrent.map(doubtOf)],
    doubts = {
      notCurrent: old.slice(0, 200),
      ...(old.length === 0 ? {} : { warningCount: old.length }),
      ...(linked.notCheckable === 0 ? {} : { notCheckable: linked.notCheckable }),
    }
  const title = safeName(job.name, 'Merge'),
    names = distinctNames(files.map((f) => safeName(job.recipients[f.row - 1]?.name ?? '', `${title} ${f.row}`))),
    named = files.map((f, i) => ({ ...f, name: `${names[i] ?? ''}.docx` })),
    bytes = packFiles(named.map((f) => ({ path: f.name, bytes: f.bytes, squeeze: false }))),
    finished = {
      revision: row.revision,
      output: { files: named.map((f) => ({ row: f.row, name: f.name })), refused },
      doubts,
    },
    id = freshId('e'),
    ends = yield* work.tx.one(export_.add, {
      id,
      artifact: row.id,
      draft: null,
      revision: row.revision,
      format: 'office',
      copy: 'clean',
      role: rankOf(role),
      name: `${title}.zip`,
      type: 'application/zip',
      path: yield* work.world.files.put(work.asking.organisation, 'exports', bytes),
      size: bytes.length,
      print: printOf(secret),
      sources: null,
    })
  if (ends === undefined) return refuse('changed_since', 'Read the template again before the merge')
  yield* work.tx.tell(sent.add, {
    ...key,
    request: null,
    print,
    did: JSON.stringify({ export: id, ...finished }),
  })
  return answer(id, ends.ends_at, finished)
})
