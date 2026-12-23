import {
  bytesOfText,
  canonicalXml,
  child,
  childrenOf,
  element,
  elementsOf,
  readXml,
  textOf,
  textOfBytes,
  writeXml,
  type Element,
} from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { contentTypes, relationTypes, type Part } from '../model/parts.ts'

export const coreProperties = (title: string | undefined, more: readonly Element[] = []): Element =>
  element(
    'cp:coreProperties',
    {
      'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
      'xmlns:dc': 'http://purl.org/dc/elements/1.1/',
      'xmlns:dcterms': 'http://purl.org/dc/terms/',
      'xmlns:xsi': 'http://www.w3.org/2001/XMLSchema-instance',
    },
    [...(title === undefined ? [] : [element('dc:title', {}, [title])]), ...more],
  )
export const corePart = (properties: Element): Part => ({
  type: contentTypes.core,
  relations: [],
  content: { kind: 'bytes', bytes: bytesOfText(writeXml(properties)) },
})
const longest = 2_000
const plain = (e: Element | undefined): string =>
  (e === undefined ? '' : textOf(e))
    .replaceAll(/[\p{Cc}]/gu, ' ')
    .trim()
    .slice(0, longest)
function dated(said: string): string | undefined {
  const found = /^(\d{4})-(\d\d)-(\d\d)T(\d\d):(\d\d):(\d\d)(?:\.\d+)?(?:Z|([+-])(\d\d):(\d\d))?$/.exec(said)
  if (found === null) return undefined
  const [year = 0, month = 0, day = 0, hour = 0, minute = 0, second = 0] = found.slice(1, 7).map(Number),
    midnight = Date.UTC(year, month - 1, day),
    ahead = (found[7] === '-' ? -1 : 1) * (Number(found[8] ?? 0) * 60 + Number(found[9] ?? 0)),
    at = midnight + ((hour * 60 + minute - ahead) * 60 + second) * 1_000
  return Number.isFinite(at) &&
    new Date(midnight).toISOString().startsWith(said.slice(0, 10)) &&
    hour < 24 &&
    minute < 60 &&
    second < 60
    ? new Date(at).toISOString().replace(/\.\d+Z$/, 'Z')
    : undefined
}
export interface OdtProperties {
  readonly isTitled: boolean
  readonly part: Part
}
export function odtProperties(root: Element | undefined): OdtProperties | undefined {
  const meta = child(root, 'office:meta'),
    said = (name: string): string => plain(child(meta, name)),
    title = said('dc:title'),
    keywords = childrenOf(meta, 'meta:keyword')
      .map(plain)
      .filter((word) => word !== '')
  const texts = [
    ['dc:subject', said('dc:subject')],
    ['dc:creator', said('meta:initial-creator')],
    ['cp:keywords', keywords.join(', ').slice(0, longest)],
    ['dc:description', said('dc:description')],
    ['cp:lastModifiedBy', said('dc:creator')],
  ] as const
  const dates = [
    ['dcterms:created', dated(said('meta:creation-date'))],
    ['dcterms:modified', dated(said('dc:date'))],
  ] as const
  const more = [
    ...texts.flatMap(([name, text]) => (text === '' ? [] : [element(name, {}, [text])])),
    ...dates.flatMap(([name, at]) => (at === undefined ? [] : [element(name, { 'xsi:type': 'dcterms:W3CDTF' }, [at])])),
  ]
  return title === '' && more.length === 0
    ? undefined
    : { isTitled: title !== '', part: corePart(coreProperties(title === '' ? undefined : title, more)) }
}
const kept: ReadonlySet<string> = new Set(['dc:title', 'dcterms:created', 'dcterms:modified', 'cp:revision'])
export function hasOtherProperties(doc: DocReader): boolean {
  const path = doc.part('')?.relations.find((r) => r.type === relationTypes.core)?.target,
    content = path === undefined ? undefined : doc.part(path)?.content
  if (content?.kind !== 'bytes') return false
  return elementsOf(readXml(canonicalXml(textOfBytes(content.bytes)))).some(
    (e) => !kept.has(e.name) && textOf(e).trim() !== '',
  )
}
