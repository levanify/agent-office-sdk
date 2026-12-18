import { chartSays, openChart } from '@office/draw'
import { elementsOf, everyElement, textOf, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { emuPerPoint } from '../model/tree.ts'

export interface ThingSaid { readonly key: string; readonly detail: string }
function printOf(bytes: Uint8Array): string {
  let hash = 0x811c9dc5
  for (const byte of bytes) hash = Math.imul(hash ^ byte, 0x01000193)
  return `${bytes.length}-${(hash >>> 0).toString(36)}`
}
const prints = new WeakMap<Uint8Array, string>()
function printKept(bytes: Uint8Array): string { const known = prints.get(bytes) ?? printOf(bytes); prints.set(bytes, known); return known }
const points = (emu: string | undefined): string => String(Math.round(Number(emu ?? 0) / emuPerPoint))
function chartSaid(doc: DocReader, path: string, id: string | undefined): string {
  const target = doc.relation(path, id)?.target, xml = target === undefined ? undefined : doc.chart(target), opened = xml?.name === 'c:chartSpace' ? openChart({ xml }) : undefined
  return opened === undefined || opened.kind === 'kept' ? 'kept' : JSON.stringify(chartSays(opened.chart))
}
export function thingSaid(doc: DocReader, path: string, node: Element): ThingSaid {
  if (node.name === 'w:footnoteReference' || node.name === 'w:endnoteReference') return { key: node.name, detail: '' }
  const shown = node.name === 'mc:AlternateContent' ? elementsOf(node)[0] ?? node : node, texts: string[] = [], pictures: string[] = [], detail: string[] = []
  let chart: string | undefined
  for (const e of everyElement(shown)) {
    const media = e.name === 'a:blip' ? e.attributes['r:embed'] ?? e.attributes['r:link'] : e.name === 'v:imagedata' ? e.attributes['r:id'] : undefined, relation = doc.relation(path, media)
    if (relation !== undefined) { const held = doc.media(relation.target); pictures.push(held === undefined ? relation.target : printKept(held.bytes)) }
    if (e.name === 'c:chart') chart = chartSaid(doc, path, e.attributes['r:id'])
    if (e.name === 'w:t' || e.name === 'm:t' || e.name === 'w:delText') texts.push(textOf(e))
    if (e.name === 'wp:extent') detail.push(`size ${points(e.attributes['cx'])} ${points(e.attributes['cy'])}`)
    if (e.name === 'a:srcRect') { const cut = ['l', 't', 'r', 'b'].map((side) => Math.round(Number(e.attributes[side] ?? 0) / 1000)); if (cut.some((n) => n !== 0)) detail.push(`cut ${cut.join(' ')}`) }
    if (e.name === 'wp:posOffset') detail.push(`at ${points(textOf(e))}`)
    if (e.name === 'wp:align') detail.push(`to ${textOf(e)}`)
    if (e.name === 'wp:docPr' && (e.attributes['descr'] ?? '') !== '') detail.push(`about ${e.attributes['descr']}`)
    if (e.name === 'wp:inline' || e.name === 'wp:anchor') detail.push(e.name)
  }
  const said = texts.join('')
  if (chart !== undefined) return { key: 'chart', detail: [chart, ...detail].join('; ') }
  return { key: pictures.length > 0 && said === '' ? `picture ${pictures.join(' ')}` : node.name.startsWith('m:') ? `maths ${said.replaceAll(/\s/g, '')}` : `object ${said}`, detail: detail.join('; ') }
}
export const isThing = (key: string): boolean => /^(picture|object|chart|maths)( |$)/.test(key)
