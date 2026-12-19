import { isRefusal, refuse, type Refusal } from '@office/core'
import { sourceFile, type SourceFileRow } from '../store/source-file.ts'
import { sourceUse } from '../store/source-use.ts'
import { upload } from '../store/upload.ts'
import type { Work } from './keeper.ts'
import { paperOf } from './paper.ts'
import type { CitedFile } from './served-type.ts'

const nowhere = ({ shownAt }: CitedFile): Refusal => refuse('not_allowed', `The file that is cited at ${shownAt ?? 'a place that is gone'} is not here, or you cannot open it`)
export async function sourceFor(work: Work, id: string): Promise<SourceFileRow | Refusal | undefined> {
  const its = await work.tx.one(sourceFile.one, { id })
  if (its === undefined || its.wherever) return its
  for (const { artifact } of await work.tx.all(sourceUse.readIn, { source: id })) {
    const about = await work.about(artifact)
    if (isRefusal(about) || about.role === undefined) continue
    const { role } = about, shown = await work.apart('cites', `${artifact} ${role}`, async () => { const of = await paperOf(work, about); return { takes: { of, role }, revision: of.revision } })
    if (isRefusal(shown)) return shown
    if (shown.made.includes(id)) return its
  }
  return undefined
}
async function kept(work: Work, id: string): Promise<SourceFileRow | Refusal | undefined> {
  const there = await sourceFor(work, id)
  if (there !== undefined) return there
  const sent = await work.tx.one(upload.one, { id })
  if (sent === undefined) return undefined
  const { path, name, size } = sent
  if (path === null) return refuse('invalid', `"${name}" has not arrived yet. Send it to the address from upload first`)
  const counted = await work.apart('countPages', id, async () => ({ takes: { bytes: await work.world.files.get(work.asking.organisation, path), name }, revision: 0 }))
  if (isRefusal(counted)) return counted
  const row = { id, name, type: 'application/pdf', size, pages: counted.made, path }
  await work.tx.tell(sourceFile.add, row)
  return { ...row, wherever: true }
}
export async function keepSources(work: Work, { artifact, branch }: { readonly artifact: string; readonly branch: string }, cited: readonly CitedFile[], earlier: readonly CitedFile[]): Promise<Refusal | undefined> {
  const before = new Set(earlier.map(citedAs)), now = new Set(cited.map((c) => c.file)), sources = [...new Set(earlier.map((c) => c.file))].filter((file) => !now.has(file))
  if (sources.length > 0) await work.tx.tell(sourceUse.noLonger, { artifact, branch, sources })
  for (const its of cited) {
    const { file, page } = its
    if (before.has(citedAs(its))) continue
    if (file.startsWith('a_')) {
      const other = await work.about(file)
      if (isRefusal(other) || other.row.gone) return nowhere(its)
      if (page !== undefined) return refuse('invalid', `"${other.row.title}" has no numbered pages. Cite it without a page, and say the place in the quote`)
      continue
    }
    const source = await kept(work, file)
    if (source === undefined) return nowhere(its)
    if (isRefusal(source)) return source
    const { name, pages } = source
    if (page !== undefined && pages === null) return refuse('unsupported', `We cannot count the pages of "${name}", so cite it without a page`)
    if (page !== undefined && page > (pages ?? 0)) return refuse('invalid', `"${name}" has ${pages} pages, so there is no page ${page}`)
    await work.tx.tell(sourceUse.cite, { source: file, artifact, branch })
  }
  return undefined
}
const citedAs = ({ file, page }: CitedFile): string => `${file} ${page ?? ''}`
export async function copySources(work: Work, artifact: string, cited: readonly CitedFile[]): Promise<void> {
  for (const file of new Set(cited.map((c) => c.file))) if (!file.startsWith('a_') && await work.tx.one(sourceFile.one, { id: file }) !== undefined) await work.tx.tell(sourceUse.cite, { source: file, artifact, branch: 'main' })
}
