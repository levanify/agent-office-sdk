import { refuse, type Refusal } from '@office/core'
import { elementsOf, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { keyOf, readKept, type Step } from './steps.ts'
import { StyleSheet } from './style-sheet.ts'
import { valueOf } from './tree.ts'

const leads = ['w:basedOn', 'w:next', 'w:link'] as const

export function whyNotStyles(doc: DocReader, steps: readonly Step[]): Refusal<'changed_since'> | undefined {
  const path = doc.related('styles'), tree = path === undefined ? undefined : doc.tree(path), next = new Map<string, Element | undefined>()
  for (const s of steps) if (s.kind === 'slot' && s.key.startsWith('w:style/') && !(s.shared !== undefined && s.xml !== null && tree !== undefined && elementsOf(tree).some((e) => keyOf(e) === s.key))) next.set(s.key, s.xml === null ? undefined : readKept(s.xml))
  if (tree === undefined || next.size === 0) return undefined
  const left = elementsOf(tree).filter((e) => !next.has(keyOf(e))), before = doc.formatting.sheet, after = new StyleSheet(withChildren(tree, [...left, ...[...next.values()].flatMap((e) => e ?? [])]), before.theme)
  for (const e of next.values()) {
    const style = e === undefined ? undefined : after.style(e.attributes['w:styleId'])
    if (style === undefined) continue
    const had = elementsOf(tree).find((x) => x.attributes['w:styleId'] === style.id), gone = leads.some((name) => { const to = valueOf(e, name); return to !== undefined && to !== valueOf(had, name) && after.style(to) === undefined })
    if (gone) return refuse('changed_since', `A style that "${style.name}" needs is no longer there`)
    const [root = style] = after.chain(style.id), was = before.style(style.id), name = style.name.trim().toLowerCase()
    if (after.style(root.basedOn) !== undefined) return refuse('changed_since', `"${style.name}" would be based on itself, because "${root.name}" is based on another style since`)
    if (was?.name !== style.name && after.all.some((s) => s.id !== style.id && s.kind === style.kind && s.name.trim().toLowerCase() === name)) return refuse('changed_since', `There is a style "${style.name}" since`)
  }
  return undefined
}
