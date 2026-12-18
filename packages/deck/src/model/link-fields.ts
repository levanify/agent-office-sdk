import { childrenOf, element, elementsOf, isElement, withChildren, type Element } from '@office/ooxml'
import { makeRun, paragraphText, runOf, runSettings, runsOf, type Stretch } from './text-body.ts'

const linkField = 'office-link'
const markOfField = (field: Element): string | undefined => (field.name === 'a:fld' && field.attributes['type'] === linkField ? `t_${(field.attributes['id'] ?? '').replace(/[^0-9a-fA-F]/g, '').toLowerCase()}` : undefined)
export const fieldIdOf = (mark: string): string => { const h = mark.slice(2).toUpperCase(); return `{${h.slice(0, 8)}-${h.slice(8, 12)}-${h.slice(12, 16)}-${h.slice(16, 20)}-${h.slice(20, 32)}}` }
export const marksIn = (body: Element | undefined): readonly string[] => childrenOf(body, 'a:p').flatMap((p) => elementsOf(p).flatMap((e) => { const mark = markOfField(e); return mark === undefined ? [] : [mark] }))
export const fieldFor = (mark: string, text: string, settings: Element | undefined): Element => element('a:fld', { id: fieldIdOf(mark), type: linkField }, [settings, element('a:t', {}, text === '' ? [] : [text])])

export function markStretch(body: Element, mark: string): Stretch | undefined {
  let at = 0
  for (const p of childrenOf(body, 'a:p')) {
    let start = at
    for (const run of runsOf(p)) { if (markOfField(run.element) === mark) return { from: start, to: start + run.text.length }; start += run.text.length }
    at += paragraphText(p).length + 1
  }
  return undefined
}
const changeField = (body: Element, mark: string, change: (field: Element) => Element): Element =>
  withChildren(body, body.children.map((p) => (!isElement(p) || !elementsOf(p).some((e) => markOfField(e) === mark) ? p : withChildren(p, p.children.map((e) => (isElement(e) && markOfField(e) === mark ? change(e) : e))))))
export const showInField = (body: Element, mark: string, text: string): Element => changeField(body, mark, (field) => fieldFor(mark, text, runSettings(field)))
export const freeField = (body: Element, mark: string): Element => changeField(body, mark, (field) => makeRun(runOf(field).text, runSettings(field)))
