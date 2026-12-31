import { Result } from 'effect'
import { readAs, publication, type Publication, type PublicationEntry } from '@office/core'
import { child, childrenOf, element, elementsOf, textOf, type Element } from '@office/ooxml'
import { tagOf } from './inline.ts'
import { runOf } from './text-changes.ts'
import { valueOf } from './tree.ts'

export const identifier = (e: Element): string | undefined => (e.name === 'w:sdt' ? tagOf(e) : undefined)
export const tagged = (tag: string, text: string): Element =>
  element('w:sdt', {}, [
    element('w:sdtPr', {}, [element('w:tag', { 'w:val': tag }), element('w:text')]),
    element('w:sdtContent', {}, [runOf(text, undefined)]),
  ])
const literal = (text: string) => runOf(text, undefined)
export function referenceFor(source: Publication): Element {
  const { key, author, title, year, url, style } = source
  return element('w:sdt', {}, [
    element('w:sdtPr', {}, [element('w:alias', { 'w:val': style }), element('w:tag', { 'w:val': 'ao-source-' + key })]),
    element('w:sdtContent', {}, [
      style === 'key' ? literal('[' + key + '] ') : undefined,
      tagged('ao-publication-author', author),
      literal(' ('),
      tagged('ao-publication-year', String(year)),
      literal('). '),
      tagged('ao-publication-title', title),
      url === undefined ? undefined : literal('. '),
      url === undefined ? undefined : tagged('ao-publication-url', url),
    ]),
  ])
}
function publicationOf(control: Element, key: string): PublicationEntry {
  const legacy = { key, legacy: true } as const
  const style = valueOf(child(control, 'w:sdtPr'), 'w:alias')
  const details = new Map<string, string>()
  for (const field of childrenOf(child(control, 'w:sdtContent'), 'w:sdt')) {
    const name = identifier(field),
      content = child(field, 'w:sdtContent')
    if (!name?.startsWith('ao-publication-') || details.has(name) || content === undefined) return legacy
    const runs = elementsOf(content)
    if (
      runs.some(
        (run) => run.name !== 'w:r' || elementsOf(run).some((item) => item.name !== 'w:t' && item.name !== 'w:rPr'),
      )
    )
      return legacy
    details.set(name, runs.flatMap((run) => childrenOf(run, 'w:t').map(textOf)).join(''))
  }
  const year = details.get('ao-publication-year')
  const url = details.get('ao-publication-url')
  if (year === undefined || !/^[1-9]\d{0,3}$/.test(year) || details.size !== (url === undefined ? 3 : 4)) return legacy
  const result = readAs(publication, {
    key,
    style,
    year: Number(year),
    author: details.get('ao-publication-author'),
    title: details.get('ao-publication-title'),
    ...(url === undefined ? {} : { url }),
  })
  return Result.isSuccess(result) ? result.success : legacy
}
export function publicationInfo(paragraph: Element) {
  const citations: string[] = [],
    publications: PublicationEntry[] = []
  for (const control of childrenOf(paragraph, 'w:sdt')) {
    const tag = identifier(control)
    if (tag === undefined) continue
    const kind = tag.startsWith('ao-cite-') ? 'ao-cite-' : tag.startsWith('ao-source-') ? 'ao-source-' : undefined
    if (kind === undefined) continue
    const key = readAs(publication.fields.key, tag.slice(kind.length))
    if (Result.isFailure(key)) continue
    if (kind === 'ao-cite-') citations.push(key.success)
    else publications.push(publicationOf(control, key.success))
  }
  return { ...(citations.length === 0 ? {} : { citations }), ...(publications.length === 0 ? {} : { publications }) }
}
