import { elementsOf, textOf, type Element } from '@office/ooxml'
import { codeForAll, type ShownCode } from './field-codes.ts'

interface OpenField { readonly own: readonly Element[]; readonly hidden: boolean; readonly code: string; readonly nested: boolean; readonly answered: boolean; readonly holds: boolean; readonly shown: boolean }
export interface FieldParts { readonly unseen: ReadonlySet<Element>; readonly codes: ReadonlyMap<Element, ShownCode> }

export function fieldParts(roots: readonly Element[], isHidden: (run: Element) => boolean): FieldParts {
  const unseen = new Set<Element>(), codes = new Map<Element, ShownCode>()
  const story = (holders: readonly Element[]): void => {
    let fields: readonly OpenField[] = []
    const inCode = (): boolean => fields.some((f) => !f.answered), onTop = (change: Partial<OpenField>, node?: Element): void => { fields = fields.map((f, i) => (i < fields.length - 1 ? f : { ...f, ...change, own: node === undefined ? f.own : [...f.own, node] })) }
    const close = (ended: boolean): void => {
      const field = fields.at(-1)
      if (field === undefined) return
      fields = fields.slice(0, -1)
      const isDrawn = field.shown || (!field.holds && !field.hidden), code = ended && isDrawn && !inCode() && !field.nested ? codeForAll(field.code) : undefined, said = field.own.filter((n) => n.name === 'w:instrText'), [first] = said
      if (code === undefined) { for (const node of field.own) unseen.add(node); return }
      for (const node of said.slice(1)) unseen.add(node)
      if (first !== undefined) codes.set(first, code)
    }
    const inRun = (run: Element): void => {
      const hidden = isHidden(run)
      for (const node of elementsOf(run)) {
        const top = fields.at(-1), kind = node.name === 'w:fldChar' ? node.attributes['w:fldCharType'] : undefined
        if (node.name === 'w:rPr') continue
        if (kind === 'begin') { if (top?.answered === false) onTop({ nested: true }); fields = [...fields, { own: [node], hidden, code: '', nested: false, answered: false, holds: false, shown: false }] }
        else if (kind !== undefined) { if (top === undefined) unseen.add(node); else { onTop({ answered: true }, node); if (kind === 'end') close(true) } }
        else if (top?.answered === false && node.name === 'w:instrText') onTop({ code: top.code + textOf(node) }, node)
        else if (inCode() || node.name === 'w:instrText') unseen.add(node)
        else { fields = fields.map((f) => ({ ...f, holds: true, shown: f.shown || !hidden })); story([node]) }
      }
    }
    const walk = (e: Element): void => { for (const c of elementsOf(e)) if (c.name === 'w:r') inRun(c); else if (c.name === 'w:txbxContent') story([c]); else walk(c) }
    for (const holder of holders) walk(holder)
    while (fields.length > 0) close(false)
  }
  story(roots)
  return { unseen, codes }
}
