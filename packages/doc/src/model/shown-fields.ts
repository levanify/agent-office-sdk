import { mayOpen } from '@office/draw'
import { elementsOf, textOf, type Element } from '@office/ooxml'
import { fieldName, fieldWords } from './inline.ts'

const open: ReadonlySet<string> = new Set(['PAGE', 'NUMPAGES', 'SECTIONPAGES', 'SECTION', 'PAGEREF', 'REF', 'NOTEREF', 'SEQ', 'TOC', 'STYLEREF', 'DATE', 'TIME', 'EQ', 'FORMTEXT', 'FORMCHECKBOX', 'FORMDROPDOWN'])
export const counts = (code: string): boolean => fieldName(code) === 'SEQ'
export function codeIsShown(code: string): boolean {
  const name = fieldName(code), [, first = ''] = fieldWords(code)
  return open.has(name) || (name === 'HYPERLINK' && (/^\\l$/i.test(first) || mayOpen(first)))
}
interface OpenField { readonly own: Element[]; readonly hidden: boolean; code: string; nested: boolean; answered: boolean; holds: boolean; shown: boolean }
export type IsHidden = (run: Element, paragraph: Element | undefined) => boolean

export function unseenFieldParts(root: Element, isHidden: IsHidden): ReadonlySet<Element> {
  const out = new Set<Element>()
  const story = (holder: Element, outer: Element | undefined): void => {
    const fields: OpenField[] = [], inCode = (): boolean => fields.some((f) => !f.answered)
    const close = (): void => {
      const field = fields.pop()
      if (field === undefined) return
      const isDrawn = field.shown || (!field.holds && !field.hidden), stays = !inCode() && !field.nested && codeIsShown(field.code) && (isDrawn || counts(field.code))
      if (!stays) for (const node of field.own) out.add(node)
    }
    const inRun = (run: Element, paragraph: Element | undefined): void => {
      const hidden = isHidden(run, paragraph)
      for (const node of elementsOf(run)) {
        const top = fields.at(-1), kind = node.name === 'w:fldChar' ? node.attributes['w:fldCharType'] : undefined
        if (node.name === 'w:rPr') continue
        if (kind === 'begin') { if (top?.answered === false) top.nested = true; fields.push({ own: [node], hidden, code: '', nested: false, answered: false, holds: false, shown: false }) }
        else if (top !== undefined && kind !== undefined) { top.own.push(node); top.answered = true; if (kind === 'end') close() }
        else if (top?.answered === false && node.name === 'w:instrText') { top.own.push(node); top.code += textOf(node) }
        else if (inCode()) out.add(node)
        else { for (const f of fields) { f.holds = true; if (!hidden) f.shown = true } story(node, paragraph) }
      }
    }
    const walk = (e: Element, paragraph: Element | undefined): void => {
      for (const c of elementsOf(e)) if (c.name === 'w:r') inRun(c, paragraph); else if (c.name === 'w:txbxContent') story(c, undefined); else walk(c, c.name === 'w:p' ? c : paragraph)
    }
    walk(holder, holder.name === 'w:p' ? holder : outer)
    while (fields.length > 0) close()
  }
  story(root, undefined)
  return out
}
