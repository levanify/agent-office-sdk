import { element, withAttributes, type Element } from '@office/ooxml'
import { value } from './assembled.ts'
import type { Data, RowLabels, Value } from './chart-spec.ts'

const textElement = (name: string, text: string): Element => element(name, {}, [text])
const point = (index: number, v: string): Element => ({ name: 'c:pt', attributes: { idx: String(index) }, children: [{ name: 'c:v', attributes: {}, children: [v] }] })
function numbers({ values, format, formats }: Data): readonly Element[] {
  const own = new Map(formats ?? [])
  return [textElement('c:formatCode', format ?? 'General'), value('c:ptCount', values.length), ...values.flatMap((v, i) => (v === null ? [] : [own.has(i) ? withAttributes(point(i, String(v)), { formatCode: own.get(i) }) : point(i, String(v))]))]
}
const texts = (values: readonly Value[]): readonly Element[] => [value('c:ptCount', values.length), ...values.flatMap((v, i) => (v === null || v === '' ? [] : [point(i, String(v))]))]

export const numberData = (name: string, data: Data, ref: string | undefined): Element =>
  element(name, {}, [ref === undefined ? element('c:numLit', {}, numbers(data)) : element('c:numRef', {}, [textElement('c:f', ref), element('c:numCache', {}, numbers(data))])])
export const textData = (name: string, values: readonly Value[], ref: string | undefined): Element =>
  element(name, {}, [ref === undefined ? element('c:strLit', {}, texts(values)) : element('c:strRef', {}, [textElement('c:f', ref), element('c:strCache', {}, texts(values))])])
export function labelData(labels: RowLabels, ref: string | undefined): Element | undefined {
  switch (labels.kind) {
    case 'none': return undefined
    case 'numbers': return numberData('c:cat', { values: labels.levels[0] ?? [], format: labels.format, formats: labels.formats }, ref)
    case 'text': return textData('c:cat', labels.levels[0] ?? [], ref)
    case 'levels': {
      const count = Math.max(0, ...labels.levels.map((l) => l.length))
      return element('c:cat', {}, [element('c:multiLvlStrRef', {}, [textElement('c:f', ref ?? ''), element('c:multiLvlStrCache', {}, [value('c:ptCount', count), ...labels.levels.map((level) => element('c:lvl', {}, texts(level).slice(1)))])])])
    }
  }
}
export const nameData = (text: string, ref: string | undefined): Element =>
  element('c:tx', {}, [ref === undefined ? textElement('c:v', text) : element('c:strRef', {}, [textElement('c:f', ref), element('c:strCache', {}, texts([text]))])])
