import { execFileSync } from 'node:child_process'
import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Grey, SeenPage, Word } from './page-score.ts'

export const dotsAnInch = 150
const signs: ReadonlyMap<string, string> = new Map([['amp', '&'], ['lt', '<'], ['gt', '>'], ['quot', '"'], ['apos', "'"]])
const read = (text: string): string => text.replaceAll(/&(#\d+|\w+);/g, (all, name: string) => (name.startsWith('#') ? String.fromCodePoint(Number(name.slice(1))) : signs.get(name) ?? all))
function greyOf(bytes: Uint8Array): Grey {
  const head = /^P5\s+(\d+)\s+(\d+)\s+255\s/.exec(new TextDecoder('latin1').decode(bytes.subarray(0, 60)))
  if (head === null) throw new Error('pdftoppm gave no grey picture')
  return { width: Number(head[1]), height: Number(head[2]), dots: bytes.subarray(head[0].length) }
}
export function pagesIn(pdf: Uint8Array): readonly SeenPage[] {
  const place = mkdtempSync(join(tmpdir(), 'pages-')), file = join(place, 'it.pdf'), size = dotsAnInch / 72
  try {
    writeFileSync(file, pdf)
    const pages = execFileSync('pdftotext', ['-bbox-layout', file, '-'], { encoding: 'utf8', maxBuffer: 1 << 28 }).split('<page ').slice(1)
    execFileSync('pdftoppm', ['-r', String(dotsAnInch), '-gray', file, join(place, 'page')])
    const pictures = readdirSync(place).filter((f) => f.endsWith('.pgm')).toSorted()
    if (pictures.length !== pages.length) throw new Error(`${pages.length} pages of text and ${pictures.length} pictures`)
    return pages.map((page, i) => ({
      words: [...page.matchAll(/<word xMin="([\d.-]+)" yMin="([\d.-]+)" xMax="([\d.-]+)" yMax="([\d.-]+)">([^<]*)</g)].map((m): Word => ({ x: Number(m[1]) * size, y: Number(m[2]) * size, right: Number(m[3]) * size, bottom: Number(m[4]) * size, text: read(m[5] ?? '') })),
      picture: greyOf(new Uint8Array(readFileSync(join(place, pictures[i] ?? '')))),
    }))
  } finally { rmSync(place, { recursive: true, force: true }) }
}
export const libreOffice = '/Applications/LibreOffice.app/Contents/MacOS/soffice'
export function pdfsByLibreOffice(files: readonly { readonly name: string; readonly bytes: Uint8Array }[]): ReadonlyMap<string, Uint8Array> {
  const place = mkdtempSync(join(tmpdir(), 'office-'))
  try {
    for (const { name, bytes } of files) writeFileSync(join(place, name), bytes)
    execFileSync(libreOffice, [`-env:UserInstallation=file://${join(place, 'profile')}`, '--headless', '--convert-to', 'pdf', '--outdir', join(place, 'out'), ...files.map((f) => join(place, f.name))], { stdio: 'ignore', timeout: 1_200_000 })
    const made = new Set(readdirSync(join(place, 'out')))
    return new Map(files.flatMap(({ name }) => { const pdf = name.replace(/\.\w+$/, '.pdf'); return made.has(pdf) ? [[name, new Uint8Array(readFileSync(join(place, 'out', pdf)))] as const] : [] }))
  } finally { rmSync(place, { recursive: true, force: true }) }
}
