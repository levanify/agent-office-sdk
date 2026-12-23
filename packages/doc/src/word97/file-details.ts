import { element, textOfBytes, type Element } from '@office/ooxml'
import { oneByteText, type Stream } from './stream.ts'

export const detailsPart = '\u0005SummaryInformation'
export const words = [
    [2, 'dc:title'],
    [3, 'dc:subject'],
    [4, 'dc:creator'],
    [5, 'cp:keywords'],
    [6, 'dc:description'],
    [8, 'cp:lastModifiedBy'],
  ] as const,
  times = [
    [12, 'dcterms:created'],
    [13, 'dcterms:modified'],
  ] as const,
  letters = { number: 2, text: 30, wide: 31, time: 64 } as const,
  utf8 = 65001,
  secondsBefore1970 = 11644473600,
  high = 0x100000000,
  mostText = 32_000
const western = 1252,
  mostDetails = 64
export function detailsIn(part: Stream): ReadonlyMap<string, string> {
  const found = new Map<string, string>()
  if (!part.holds(0, 48) || part.word(0) !== 0xfffe) return found
  const set = part.long(44)
  if (!part.holds(set, 8)) return found
  const places = new Map<number, number>(),
    count = Math.min(mostDetails, part.long(set + 4))
  for (let i = 0; i < count && part.holds(set + 8 + 8 * i, 8); i++)
    places.set(part.long(set + 8 + 8 * i), set + part.long(set + 12 + 8 * i))
  const pageAt = places.get(1),
    page = pageAt !== undefined && part.holds(pageAt, 6) ? part.word(pageAt + 4) : western
  for (const [id, name] of words) {
    const at = places.get(id)
    if (at === undefined || !part.holds(at, 8)) continue
    const type = part.long(at),
      size = Math.min(mostText, part.long(at + 4))
    if (type === letters.wide && part.holds(at + 8, 2 * size)) found.set(name, part.text(at + 8, size))
    if (type !== letters.text || !part.holds(at + 8, size)) continue
    const { bytes } = part.part(at + 8, size)
    if (page === utf8) found.set(name, textOfBytes(bytes))
    else if (page === western || bytes.every((byte) => byte < 128)) found.set(name, oneByteText(bytes))
  }
  for (const [id, name] of times) {
    const at = places.get(id)
    if (at === undefined || !part.holds(at, 12) || part.long(at) !== letters.time) continue
    const seconds = Math.floor((part.long(at + 8) * high + part.long(at + 4)) / 1e7) - secondsBefore1970
    if (seconds > 0 && seconds < 253402300800)
      found.set(name, new Date(seconds * 1000).toISOString().replace('.000Z', 'Z'))
  }
  return found
}
export function coreOf(details: ReadonlyMap<string, string>): Element | undefined {
  const children = [...details].flatMap(([name, value]) => {
    const clean = value.replace(/\0[\s\S]*$/, '').trim()
    if (clean === '') return []
    return [element(name, name.startsWith('dcterms:') ? { 'xsi:type': 'dcterms:W3CDTF' } : {}, [clean])]
  })
  return children.length === 0
    ? undefined
    : element(
        'cp:coreProperties',
        {
          'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
          'xmlns:dc': 'http://purl.org/dc/elements/1.1/',
          'xmlns:dcterms': 'http://purl.org/dc/terms/',
          'xmlns:xsi': 'http://www.w3.org/2001/XMLSchema-instance',
        },
        children,
      )
}
