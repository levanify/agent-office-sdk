import { idOf } from '../model/tree.ts'
import type { Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { PageShape } from '../model/measures.ts'
import type { RunFormat } from '../model/run-format.ts'
import type { StyleLayers } from '../model/style-sheet.ts'
import { sharedWords } from '../read/word-changes.ts'
import type { CellDress } from './cell-layers.ts'

export interface Values {
  readonly textBefore: string
  readonly textAfter: string
}
export interface WordValues extends Values {
  readonly text: string
}
export interface Dressed {
  readonly doc: DocReader
  readonly element: Element
  readonly inside: StyleLayers
}
type Said = Readonly<Record<string, string>>

function said(value: unknown): string {
  if (value === undefined) return 'none'
  if (typeof value === 'boolean') return value ? 'yes' : 'no'
  if (typeof value === 'number') return String(Math.round(value * 100) / 100)
  if (typeof value === 'string') return value
  if (Array.isArray(value)) return value.length === 0 ? 'none' : value.map(said).join(' and ')
  const parts = Object.entries(value ?? {}).filter(([, its]) => its !== undefined)
  return parts.length === 0 ? 'none' : parts.map(([name, its]) => `${name} ${said(its)}`).join(' ')
}
const sayings = (values: object): Said => Object.fromEntries(Object.entries(values).map(([name, v]) => [name, said(v)]))
function apart(before: Said, after: Said): Values | undefined {
  const names = [...new Set([...Object.keys(before), ...Object.keys(after)])].filter(
      (name) => before[name] !== after[name],
    ),
    line = (its: Said) => names.map((name) => `${name}: ${its[name] ?? 'none'}`).join(', ')
  return names.length === 0 ? undefined : { textBefore: line(before), textAfter: line(after) }
}
export const shapesApart = (before: PageShape, after: PageShape) => apart(sayings(before), sayings(after))

function dressSaid({ fill, vertical, margin, lines }: CellDress): Said {
  return sayings({ fill, vertical, margin, lines })
}
export const dressesApart = (before: CellDress, after: CellDress) => apart(dressSaid(before), dressSaid(after))

function paragraphSaid({ doc, element, inside }: Dressed): Said {
  const format = doc.formatting.paragraph(element, inside),
    id = idOf(element),
    label = id === undefined ? undefined : doc.label(id)
  return sayings({
    ...format,
    list: label === undefined ? undefined : `${label.level.format} level ${label.depth + 1}`,
  })
}
export const paragraphsApart = (before: Dressed, after: Dressed) => apart(paragraphSaid(before), paragraphSaid(after))

const beyondLatin = /[\u0590-\u08FF\u0E00-\u0E7F\u2E80-\u9FFF\uAC00-\uD7AF\uFF00-\uFFEF]/u
function visible(look: RunFormat, text: string): Said {
  const others = beyondLatin.test(text) ? {} : { eastAsianFont: undefined, complexFont: undefined }
  return sayings({ ...look, ...others, language: undefined })
}
function looksIn({ doc, element, inside }: Dressed) {
  const shown = doc.inline(element).pieces.filter((x) => x.deleted === undefined && x.to > x.from),
    known = new Map<number, Said>()
  let last = 0
  return (at: number): Said => {
    if ((shown[last]?.from ?? 0) > at) last = 0
    while (last < shown.length - 1 && (shown[last]?.to ?? 0) <= at) last++
    const piece = shown[last],
      its = known.get(last) ?? visible(doc.formatting.run(piece?.run, element, inside), piece?.text ?? '')
    known.set(last, its)
    return its
  }
}
export function wordsApart(before: Dressed, after: Dressed): readonly WordValues[] {
  const old = before.doc.inline(before.element).text,
    now = after.doc.inline(after.element).text,
    [oldLook, nowLook] = [looksIn(before), looksIn(after)],
    known = new Map<Said, Map<Said, Values | undefined>>(),
    out: WordValues[] = []
  let end = -1
  for (const word of sharedWords(old, now))
    for (let i = 0; i < word.length; i++) {
      const was = oldLook(word.before + i),
        is = nowLook(word.after + i),
        row = known.get(was) ?? new Map<Said, Values | undefined>(),
        values = row.has(is) ? row.get(is) : apart(was, is),
        at = word.after + i,
        last = out.at(-1)
      known.set(was, row.set(is, values))
      if (values === undefined) continue
      const goesOn = last?.textBefore === values.textBefore && last.textAfter === values.textAfter,
        between = now.slice(end, at)
      if (last !== undefined && goesOn && between.trim() === '')
        out.splice(-1, 1, { ...last, text: `${last.text}${between}${now[at] ?? ''}` })
      else out.push({ ...values, text: now[at] ?? '' })
      end = at + 1
    }
  return out
}
