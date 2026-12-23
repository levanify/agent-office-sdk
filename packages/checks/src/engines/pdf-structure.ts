import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { dotsAnInch, pagesIn } from './read-pages.ts'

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
const pageHeight = (page: string): number => Number(/\/MediaBox \[\S+ \S+ \S+ (\S+)\]/.exec(page)?.[1])
const listed = (body: string, key: string): readonly string[] =>
  [...(new RegExp(`/${key} \\[([^\\]]*)\\]`).exec(body)?.[1] ?? '').matchAll(/(\d+) 0 R/g)].map((m) => m[1] ?? '')
function jumpsIn(pdf: Uint8Array, targets: ReadonlyMap<string, number>): readonly PdfJump[] {
  const objects = new Map(
    [
      ...Buffer.from(pdf)
        .toString('latin1')
        .matchAll(/(\d+) 0 obj\n([\s\S]*?)\nendobj/g),
    ].map(([, id = '', body = '']) => [id, body]),
  )
  const kids = [...objects.values()].flatMap((body) => listed(body, 'Kids')),
    seen = pagesIn(pdf),
    dots = dotsAnInch / 72
  return kids.flatMap((id, i) => {
    const page = objects.get(id) ?? '',
      height = pageHeight(page)
    return listed(page, 'Annots').flatMap((annotation) => {
      const body = objects.get(annotation) ?? '',
        action = objects.get(/\/A (\d+) 0 R/.exec(body)?.[1] ?? '') ?? '',
        [, left, bottom, right, top] = (/\/Rect \[(\S+) (\S+) (\S+) (\S+)\]/.exec(body) ?? []).map(Number),
        name = /\/D \(([^)]*)\)/.exec(action)?.[1],
        web = /\/URI \(([^)]*)\)/.exec(action)?.[1]
      if (left === undefined || bottom === undefined || right === undefined || top === undefined) return []
      const inside = (seen[i]?.words ?? []).filter(({ x, y, right: end, bottom: low }) => {
        const across = (x + end) / 2 / dots,
          down = height - (y + low) / 2 / dots
        return across > left && across < right && down > bottom && down < top
      })
      return [
        {
          page: i + 1,
          words: inside.map((word) => word.text).join(' '),
          to: web ?? `page ${targets.get(name ?? '') ?? 'missing'}`,
        },
      ]
    })
  })
}
export function structureOf(pdf: Uint8Array): PdfStructure {
  const place = mkdtempSync(join(tmpdir(), 'structure-')),
    file = join(place, 'it.pdf')
  try {
    writeFileSync(file, pdf)
    execFileSync('pdftohtml', ['-xml', '-i', '-hidden', file, join(place, 'it')], { stdio: 'ignore' })
    const targets = new Map(
      [
        ...execFileSync('pdfinfo', ['-dests', file], { encoding: 'utf8' }).matchAll(/^\s*(\d+) \[.*\] "([^"]*)"\s*$/gm),
      ].map(([, page, name = '']) => [name, Number(page)]),
    )
    return {
      jumps: jumpsIn(pdf, targets),
      entries: entriesIn(readFileSync(join(place, 'it.xml'), 'utf8')),
      names: [...targets.keys()],
    }
  } finally {
    rmSync(place, { recursive: true, force: true })
  }
}
