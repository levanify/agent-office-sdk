import { child, elementsOf, everyElement, textOf, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { pageShape } from '../model/measures.ts'
import { rowsOf } from '../model/flow.ts'
import { seatsOf } from '../model/table-grid.ts'
import { plainerParagraph } from './comparison.ts'
import { idOf, valueOf } from '../model/tree.ts'
import { edgeKinds, edgePath } from '../model/section-changes.ts'

const leftAside: ReadonlySet<string> = new Set(['eastAsianFont', 'complexFont', 'language', 'kerning', 'list', 'noHyphens', 'framed', 'snaps'])
const plain = (format: object): string => JSON.stringify(Object.entries<unknown>({ ...format }).filter(([name]) => !leftAside.has(name)).toSorted(([a], [b]) => (a < b ? -1 : 1)).map(([name, value]) => [name, typeof value === 'number' ? Math.round(value * 100) / 100 : value]))
const styleName = (doc: DocReader, id: string | undefined): string => doc.formatting.sheet.style(id)?.name.toLowerCase() ?? ''

function seenParagraph(doc: DocReader, path: string, p: Element): string {
  const pieces: string[] = []
  let look = '', deep = 0
  const add = (text: string, run: Element, track: string): void => { const next = `${plain(doc.formatting.run(run, p))}${track}`; pieces.push(next === look ? text : `\n   {${next}}${text}`); look = next }
  const inRun = (run: Element, track: string): void => {
    for (const x of elementsOf(run)) {
      if (x.name === 'w:fldChar') { const kind = x.attributes['w:fldCharType']; if (kind === 'begin') { deep++; add('[field]', run, track) } else if (kind === 'end') deep-- }
      else if (x.name === 'w:t' || x.name === 'w:delText') { if (deep === 0) add(textOf(x), run, track) }
      else if (x.name === 'w:drawing') { const blip = [...everyElement(x)].find((e) => e.name === 'a:blip'), media = doc.relation(path, blip?.attributes['r:embed'])?.target, size = [...everyElement(x)].find((e) => e.name === 'wp:extent'); add(`[picture ${media === undefined ? '' : doc.media(media)?.bytes.join()} ${size?.attributes['cx']}x${size?.attributes['cy']}]`, run, track) }
      else if (/^w:(footnote|endnote)Reference$/.test(x.name)) { const notes = doc.related(x.name === 'w:footnoteReference' ? 'footnotes' : 'endnotes'), note = notes === undefined ? undefined : doc.story(notes)?.blocks.find((n) => n.attributes['w:id'] === x.attributes['w:id']); add(`[note ${note === undefined || notes === undefined ? 'missing' : elementsOf(note).map((b) => seenBlock(doc, notes, b)).join()}]`, run, track) }
      else if (/^w:(br|tab|cr)$/.test(x.name)) add(`[${x.name} ${x.attributes['w:type'] ?? ''}]`, run, track)
    }
  }
  const walk = (e: Element, track: string): void => {
    for (const c of elementsOf(e)) {
      if (c.name === 'w:r') inRun(c, track)
      else if (c.name === 'w:fldSimple') pieces.push('[field]')
      else if (/^w:(ins|del|moveFrom|moveTo)$/.test(c.name)) walk(c, `${/ins|moveTo/.test(c.name) ? 'added' : 'deleted'} by ${c.attributes['w:author'] ?? ''}`)
      else if (c.name === 'w:hyperlink') walk(c, `${track} to ${doc.relation(path, c.attributes['r:id'])?.target ?? c.attributes['w:anchor'] ?? ''}`)
      else if (c.name !== 'w:pPr') walk(c, track)
    }
  }
  walk(p, '')
  const label = doc.label(idOf(p) ?? doc.body.id), mark = child(child(p, 'w:pPr'), 'w:rPr'), joined = (mark === undefined ? [] : elementsOf(mark)).flatMap((e) => (/^w:(ins|moveTo)$/.test(e.name) ? [`added ${e.attributes['w:author'] ?? ''}`] : /^w:(del|moveFrom)$/.test(e.name) ? [`deleted ${e.attributes['w:author'] ?? ''}`] : [])).join()
  return `p ${styleName(doc, doc.formatting.styleOf(p))} ${label?.text ?? ''} ${joined} ${plain(plainerParagraph(doc.formatting.paragraph(p)))}${pieces.join('')}`
}
function seenBlock(doc: DocReader, path: string, e: Element): string {
  if (e.name === 'w:p') return seenParagraph(doc, path, e)
  if (e.name !== 'w:tbl') return elementsOf(e).filter((c) => /^w:(p|tbl|sdt|sdtContent)$/.test(c.name)).map((c) => seenBlock(doc, path, c)).join('\n')
  return `table ${styleName(doc, valueOf(child(e, 'w:tblPr'), 'w:tblStyle'))}\n${rowsOf(e).map((row, i) => ` row ${child(child(row, 'w:trPr'), 'w:tblHeader') !== undefined} ${child(child(row, 'w:trPr'), 'w:ins')?.attributes['w:author'] ?? ''}\n${seatsOf(row, i).map((s) => `  cell ${s.column}+${s.wide} ${s.merge} ${child(child(s.cell, 'w:tcPr'), 'w:shd')?.attributes['w:fill'] ?? ''}\n${elementsOf(s.cell).filter((c) => c.name !== 'w:tcPr').map((c) => seenBlock(doc, path, c)).join('\n')}`).join('\n')}`).join('\n')}`
}
export function seen(doc: DocReader): string {
  const sections = doc.sections.map((s) => { const { width, height, top, bottom, left, right, columns } = pageShape(s.properties); return `section ${JSON.stringify([width, height, top, bottom, left, right, columns.length])}\n${edgeKinds.map((kind) => { const path = edgePath(doc, s, kind, 'default'), story = path === undefined ? undefined : doc.story(path); return `${kind}: ${story === undefined || path === undefined ? '' : story.blocks.map((b) => seenBlock(doc, path, b)).join('\n')}` }).join('\n')}` })
  return [...doc.body.blocks.map((b) => seenBlock(doc, doc.main, b)).filter((text) => text !== ''), ...sections, ...doc.margin.comments.map((c) => `comment ${c.byName}: ${c.text} ${c.open} ${c.replies.map((r) => `${r.byName}: ${r.text}`).join()}`).toSorted((a, b) => (a < b ? -1 : 1))].join('\n')
}
