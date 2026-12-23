import { attribute, everyElement, type Element } from '../xml/element.ts'
import { found, type Found } from './fault.ts'

const about: ReadonlySet<string> = new Set(['xdr:cNvPr', 'p:cNvPr'])
export function checkShapeIds(tree: Element): readonly Found[] {
  const faults: Found[] = [],
    seen = new Set<string>()
  const walk = (e: Element): void => {
    if (e.name === 'p:oleObj') return
    if (about.has(e.name)) {
      const id = attribute(e, 'id') ?? ''
      if (seen.has(id)) faults.push(found('same id', `${e.name} ${id}`, 'Two shapes have the same ID'))
      seen.add(id)
    }
    if (e.name === 'mc:AlternateContent') {
      for (const c of e.children)
        if (typeof c !== 'string') {
          walk(c)
          return
        }
      return
    }
    for (const c of e.children) if (typeof c !== 'string') walk(c)
  }
  walk(tree)
  return faults
}
export function checkAnchors(tree: Element): readonly Found[] {
  const faults: Found[] = []
  for (const e of everyElement(tree))
    if (e.name === 'xdr:ext' || e.name === 'a:ext')
      for (const side of ['cx', 'cy'])
        if (Number(attribute(e, side) ?? 0) < 0) faults.push(found('bad place', e.name, 'A size cannot be negative'))
  return faults
}
