import { readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { loadFonts } from '../../draw/src/public.ts'
import { OpenArtifact } from '../../core/src/public.ts'
import { doc, documentPages, openSnapshot, readDocument, saveSnapshot, snapshotFor } from '../../doc/src/public.ts'

const root = new URL('../../../', import.meta.url).pathname, [folder = join(root, 'reference'), only = ''] = process.argv.slice(2)
const fonts = await loadFonts(async (file) => new Uint8Array(readFileSync(new URL(`../../draw/fonts/${file}`, import.meta.url))))
const plain = (key, value) => (key === 'media' ? 'a picture' : key === 'crop' ? 'its part' : key === 'to' || key === 'link' ? undefined : value instanceof Uint8Array ? value.length : value)
const drawn = (doc) => { const pages = documentPages(doc, fonts); return Array.from({ length: pages.count }, (_, i) => JSON.stringify(pages.page(i).instructions, plain)) }
const settling = { now: '2026-12-19T00:00:00.000Z', fresh: 'no' }, context = { ids: { next: () => `v${n++}` }, author: 'u_1', authorName: 'A', now: settling.now, via: 'web' }
let n = 0
const reviewed = (given) => { const file = new OpenArtifact(doc, saveSnapshot(given)); file.request([{ edit: 'reviewChanges', changes: 'all', accept: true }], context, settling); return file.reader }
const firstOther = (a, b) => { let i = 0; while (i < a.length && a[i] === b[i]) i++; return `${a.slice(Math.max(0, i - 100), i + 140)}\n      became\n      ${b.slice(Math.max(0, i - 100), i + 140)}` }

let same = 0, unread = 0, other = 0
for (const file of readdirSync(folder, { recursive: true }).filter((f) => f.endsWith('.docx') && f.includes(only)).sort()) {
  let given
  try { given = reviewed(readDocument(new Uint8Array(readFileSync(join(folder, file))), 'File').doc) } catch { unread++; continue }
  try {
    const mine = drawn(given), theirs = drawn(openSnapshot(snapshotFor(given, 'viewer'))), at = mine.findIndex((page, i) => page !== theirs[i])
    if (at < 0 && mine.length === theirs.length) { same++; continue }
    other++
    console.log(`${file}: page ${at + 1} of ${mine.length} (${theirs.length})\n      ${firstOther(mine[at] ?? '', theirs[at] ?? '')}`)
  } catch (problem) { other++; console.log(`${file}: ${problem.stack?.split('\n').slice(0, 3).join(' ')}`) }
}
console.log(`${same} documents look the same to a viewer, ${other} do not, ${unread} cannot be opened`)
if (other > 0) process.exitCode = 1
