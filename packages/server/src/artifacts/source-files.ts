import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { sourceFile, type SourceFileRow } from '../store/source-file.ts'
import { sourceUse } from '../store/source-use.ts'
import { upload } from '../store/upload.ts'
import type { Work } from './keeper.ts'
import { paperOf } from './paper.ts'
import type { CitedFile } from './served-type.ts'

const nowhere = ({ shownAt }: CitedFile): Refusal =>
  refuse(
    'not_allowed',
    `The file that is cited at ${shownAt ?? 'a place that is gone'} is not here, or you cannot open it`,
  )
export const sourceFor = Effect.fn('sourceFor')(function* (
  work: Work,
  id: string,
): Effect.fn.Return<SourceFileRow | Refusal | undefined, Trouble> {
  const its = yield* work.tx.one(sourceFile.one, { id })
  if (its === undefined || its.wherever) return its
  for (const { artifact } of yield* work.tx.all(sourceUse.readIn, { source: id })) {
    const about = yield* work.about(artifact)
    if (isRefusal(about) || about.role === undefined) continue
    const { role } = about,
      shown = yield* work.apart('cites', `${artifact} ${role}`, () =>
        Effect.gen(function* () {
          const of = yield* paperOf(work, about)
          return { takes: { of, role }, revision: of.revision }
        }),
      )
    if (isRefusal(shown)) return shown
    if (shown.made.includes(id)) return its
  }
  return undefined
})
const kept = Effect.fn('kept')(function* (
  work: Work,
  id: string,
): Effect.fn.Return<SourceFileRow | Refusal | undefined, Trouble> {
  const there = yield* sourceFor(work, id)
  if (there !== undefined) return there
  const sent = yield* work.tx.one(upload.one, { id })
  if (sent === undefined) return undefined
  const { path, name, size } = sent
  if (path === null) return refuse('invalid', `"${name}" has not arrived yet. Send it to the address from upload first`)
  const counted = yield* work.apart('countPages', id, () =>
    Effect.gen(function* () {
      return { takes: { bytes: yield* work.world.files.get(work.asking.organisation, path), name }, revision: 0 }
    }),
  )
  if (isRefusal(counted)) return counted
  const row = { id, name, type: 'application/pdf', size, pages: counted.made, path }
  yield* work.tx.tell(sourceFile.add, row)
  return { ...row, wherever: true }
})
export const keepSources = Effect.fn('keepSources')(function* (
  work: Work,
  { artifact, branch }: { readonly artifact: string; readonly branch: string },
  cited: readonly CitedFile[],
  earlier: readonly CitedFile[],
): Effect.fn.Return<Refusal | undefined, Trouble> {
  const before = new Set(earlier.map(citedAs)),
    now = new Set(cited.map((c) => c.file)),
    sources = [...new Set(earlier.map((c) => c.file))].filter((file) => !now.has(file))
  if (sources.length > 0) yield* work.tx.tell(sourceUse.noLonger, { artifact, branch, sources })
  for (const its of cited) {
    const { file, page } = its
    if (before.has(citedAs(its))) continue
    if (file.startsWith('a_')) {
      const other = yield* work.about(file)
      if (isRefusal(other) || other.row.gone) return nowhere(its)
      if (page !== undefined)
        return refuse(
          'invalid',
          `"${other.row.title}" has no numbered pages. Cite it without a page, and say the place in the quote`,
        )
      continue
    }
    const source = yield* kept(work, file)
    if (source === undefined) return nowhere(its)
    if (isRefusal(source)) return source
    const { name, pages } = source
    if (page !== undefined && pages === null)
      return refuse('unsupported', `We cannot count the pages of "${name}", so cite it without a page`)
    if (page !== undefined && page > (pages ?? 0))
      return refuse('invalid', `"${name}" has ${pages} pages, so there is no page ${page}`)
    yield* work.tx.tell(sourceUse.cite, { source: file, artifact, branch })
  }
  return undefined
})
const citedAs = ({ file, page }: CitedFile): string => `${file} ${page ?? ''}`
export const copySources = Effect.fn('copySources')(function* (
  work: Work,
  artifact: string,
  cited: readonly CitedFile[],
): Effect.fn.Return<void, Trouble> {
  for (const file of new Set(cited.map((c) => c.file)))
    if (!file.startsWith('a_') && (yield* work.tx.one(sourceFile.one, { id: file })) !== undefined)
      yield* work.tx.tell(sourceUse.cite, { source: file, artifact, branch: 'main' })
})
