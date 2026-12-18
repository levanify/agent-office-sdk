import { element, withAttributes, type Element } from '@office/ooxml'
import { value } from './assembled.ts'
import { readsCells } from './read-data.ts'
import type { Data, KeptBeside, RowLabels, Value } from './chart-spec.ts'

const textElement = (name: string, text: string): Element => element(name, {}, [text])
const point = (index: number, v: string): Element => ({ name: 'c:pt', attributes: { idx: String(index) }, children: [{ name: 'c:v', attributes: {}, children: [v] }] })
function numbers({ values, format, formats }: Data): readonly Element[] {
  const own = new Map(formats ?? [])
  return [textElement('c:formatCode', format ?? 'General'), value('c:ptCount', values.length), ...values.flatMap((v, i) => (v === null ? [] : [own.has(i) ? withAttributes(point(i, String(v)), { formatCode: own.get(i) }) : point(i, String(v))]))]
}
const inReference = (kept: KeptBeside | undefined, ref: string): readonly Element[] => (kept === undefined || (kept.from !== ref && readsCells(kept.inReference)) ? [] : kept.inReference), inCache = (kept: KeptBeside | undefined): readonly Element[] => kept?.inCache ?? []
const texts = (values: readonly Value[]): readonly Element[] => [value('c:ptCount', values.length), ...values.flatMap((v, i) => (v === null || v === '' ? [] : [point(i, String(v))]))]

export const numberData = (name: string, data: Data, ref: string | undefined): Element =>
  element(name, {}, [ref === undefined ? element('c:numLit', {}, [...numbers(data), ...inCache(data.kept)]) : element('c:numRef', {}, [textElement('c:f', ref), element('c:numCache', {}, [...numbers(data), ...inCache(data.kept)]), ...inReference(data.kept, ref)])])
export const textData = (name: string, values: readonly Value[], ref: string | undefined, kept?: KeptBeside): Element =>
  element(name, {}, [ref === undefined ? element('c:strLit', {}, [...texts(values), ...inCache(kept)]) : element('c:strRef', {}, [textElement('c:f', ref), element('c:strCache', {}, [...texts(values), ...inCache(kept)]), ...inReference(kept, ref)])])
export function labelData(labels: RowLabels, ref: string | undefined, kept?: KeptBeside): Element | undefined {
  switch (labels.kind) {
    case 'none': return undefined
    case 'numbers': return numberData('c:cat', { values: labels.levels[0] ?? [], format: labels.format, formats: labels.formats, kept }, ref)
    case 'text': return textData('c:cat', labels.levels[0] ?? [], ref, kept)
    case 'levels': {
      const count = labels.levels.reduce((most, l) => Math.max(most, l.length), 0)
      return element('c:cat', {}, [element('c:multiLvlStrRef', {}, [textElement('c:f', ref ?? ''), element('c:multiLvlStrCache', {}, [value('c:ptCount', count), ...labels.levels.map((level) => element('c:lvl', {}, texts(level).slice(1))), ...inCache(kept)]), ...inReference(kept, ref ?? '')])])
    }
  }
}
export const nameData = (text: string, ref: string | undefined, kept?: KeptBeside): Element =>
  element('c:tx', {}, [ref === undefined ? textElement('c:v', text) : element('c:strRef', {}, [textElement('c:f', ref), element('c:strCache', {}, [...texts([text]), ...inCache(kept)]), ...inReference(kept, ref)])])
