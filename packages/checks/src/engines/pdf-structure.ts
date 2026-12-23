import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

export interface PdfJump {
  readonly page: number
  readonly words: string
  readonly to: string
}
export interface PdfEntry {
  readonly level: number
  readonly title: string
  readonly page: number
}
export interface PdfStructure {
  readonly jumps: readonly PdfJump[]
  readonly entries: readonly PdfEntry[]
  readonly names: readonly string[]
}
const plain = (xml: string): string =>
  xml
    .replaceAll(/<[^>]+>/g, '')
    .replaceAll('&lt;', '<')
    .replaceAll('&gt;', '>')
    .replaceAll('&quot;', '"')
    .replaceAll('&amp;', '&')
    .trim()
function entriesIn(xml: string): readonly PdfEntry[] {
  let level = 0
  return [...xml.matchAll(/<outline>|<\/outline>|<item page="(\d+)">([^<]*)<\/item>/g)].flatMap(
    ([all, page, title = '']) => {
      if (all === '<outline>') level++
      if (all === '</outline>') level--
      return page === undefined ? [] : [{ level, title: plain(title), page: Number(page) }]
    },
  )
}
export function structureOf(pdf: Uint8Array): PdfStructure {
  const place = mkdtempSync(join(tmpdir(), 'structure-')),
    file = join(place, 'it.pdf')
  try {
    writeFileSync(file, pdf)
    execFileSync('pdftohtml', ['-xml', '-i', '-hidden', file, join(place, 'it')], { stdio: 'ignore' })
    const xml = readFileSync(join(place, 'it.xml'), 'utf8'),
      names = execFileSync('pdfinfo', ['-dests', file], { encoding: 'utf8' })
    return {
      jumps: xml
        .split('<page ')
        .slice(1)
        .flatMap((page) =>
          [...page.matchAll(/<a href="([^"]*)">(.*?)<\/a>/g)].map(([, to = '', words = '']) => ({
            page: Number(/number="(\d+)"/.exec(page)?.[1]),
            words: plain(words),
            to: to.replace(/^.*#/, 'page '),
          })),
        ),
      entries: entriesIn(xml),
      names: [...names.matchAll(/"([^"]*)"\s*$/gm)].map((m) => m[1] ?? ''),
    }
  } finally {
    rmSync(place, { recursive: true, force: true })
  }
}
