import { statSync } from 'node:fs'
import { readdir, readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { read as showDeck, readDeck } from '@office/deck'
import { read as showDocument, readDocument } from '@office/doc'
import { openChart } from '@office/draw'
import { NotAnOfficeFile, OfficePackage } from '@office/ooxml'
import { readSheet, readWorkbook } from '@office/sheet'
import { chartInFile } from './uploaded-chart.ts'

type Where = keyof typeof chartInFile
export interface OfficeChart { readonly where: Where; readonly path: string; readonly name: string; readonly file: Uint8Array }
export interface OfficeCharts { readonly charts: readonly OfficeChart[]; readonly kept: readonly string[] }

export const reference = fileURLToPath(new URL('../../../../reference/', import.meta.url))
const asked = { what: 'content', place: undefined, after: undefined, limit: 1_000_000, role: 'owner' } as const, largest = 400_000
const ends: Readonly<Record<string, Where>> = { pptx: 'deck', docx: 'text', xlsx: 'sheet' }
const whereOf = (path: string): Where | undefined => ends[path.slice(path.lastIndexOf('.') + 1).toLowerCase()]
const named: Readonly<Record<Where, (file: Uint8Array) => readonly string[]>> = {
  deck: (file) => { const shown = showDeck(readDeck(file, 'Charts').deck, asked); return 'refused' in shown ? [] : (shown.text ?? []).flatMap((t) => (t.kind === 'chart' ? [t.place] : [])) },
  text: (file) => { const shown = showDocument(readDocument(file, 'Charts').doc, asked); return 'refused' in shown ? [] : [...(shown.text ?? [])].flatMap((t) => (t.kind === 'chart' ? [t.place] : [])) },
  sheet: (file) => { const { book } = readWorkbook(file, { title: 'Charts', zone: 'UTC' }), shown = readSheet(book, { ...asked, what: 'outline' }); return 'refused' in shown ? [] : (shown.outline ?? []).flatMap((o) => { const name = /^Chart (.+?)(?:: .*)?$/.exec(o.title)?.[1]; return name === undefined ? [] : [`${o.place.slice(0, o.place.lastIndexOf('!'))}!${name}`] }) },
}
const madeByOffice = (file: Uint8Array): boolean => {
  try { const pack = OfficePackage.open(file); return pack.paths.some((p) => /\/charts\/chart[^/]*\.xml$/.test(p)) && /<(?:\w+:)?Application>Microsoft (?:Macintosh )?(?:Office )?(?:Excel|PowerPoint|Word)</.test(pack.text('docProps/app.xml') ?? '') } catch (error) { if (error instanceof NotAnOfficeFile) return false; throw error }
}
export async function officeCharts(folder = reference): Promise<OfficeCharts> {
  const charts: OfficeChart[] = [], kept: string[] = [], all = statSync(folder, { throwIfNoEntry: false })?.isDirectory() === true ? await readdir(folder, { recursive: true }) : []
  for (const path of all.filter((p) => whereOf(p) !== undefined && !/(?:^|\/)(?:node_modules|\.git)\//.test(p)).toSorted()) {
    const where = whereOf(path), file = new Uint8Array(await readFile(join(folder, path)))
    if (where === undefined || file.length > largest || !madeByOffice(file)) continue
    try {
      for (const name of named[where](file)) {
        const opened = openChart(chartInFile[where](file, name).files())
        if (opened.kind === 'kept') kept.push(`${path} ${name}: ${opened.why}`); else charts.push({ where, path, name, file })
      }
    } catch (cause) { throw new Error(`${path} cannot be read`, { cause }) }
  }
  return { charts, kept }
}
