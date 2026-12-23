import { child, element, elementsOf, type Element } from '@office/ooxml'
import { bareParagraph } from './block-steps.ts'
import { cellsOf, paragraphsIn } from './flow.ts'
import type { BlockId } from './ids.ts'
import { tagOf } from './inline.ts'
import { replacedWords, writtenIn } from './placeholders.ts'
import { setting, withId } from './tree.ts'

export type Kind = 'blocks' | 'rows'
export interface Section {
  readonly name: string
  readonly was: readonly Element[]
  readonly template: readonly Element[]
  readonly rows?: number
}
export interface Problem {
  readonly at: Element
  readonly says: string
}
interface Mark {
  readonly from: number
  readonly to: number
  readonly opens: boolean
  readonly name: string
}
const marksIn = (text: string): readonly Mark[] =>
  [...text.matchAll(/\{\{([#/])([A-Za-z][A-Za-z0-9_]{0,31})\}\}/g)].map(
    ({ 0: said, 1: sign, 2: name = '', index }) => ({
      from: index,
      to: index + said.length,
      opens: sign === '#',
      name,
    }),
  )
const lines = (e: Element): readonly Element[] =>
  e.name === 'w:p' ? [e] : e.name === 'w:tr' ? cellsOf(e).flatMap((c) => [...paragraphsIn(elementsOf(c))]) : []
const allMarks = (e: Element): readonly Mark[] => lines(e).flatMap((p) => marksIn(writtenIn(p).text))
const alone = (p: Element): boolean => /^\s*\{\{[#/][^{}]*\}\}\s*$/.test(writtenIn(p).text)
export const strayMarks = (p: Element): readonly string[] =>
  marksIn(writtenIn(p).text).map((m) => `{{${m.opens ? '#' : '/'}${m.name}}}`)
export function withoutMarks(row: Element): Element {
  const cleared = new Map(
    lines(row).map((p) => {
      const written = writtenIn(p),
        marks = marksIn(written.text)
      return [
        p,
        replacedWords(
          p,
          written,
          marks.map(({ from, to }) => ({ from, to, value: '' })),
        ),
      ] as const
    }),
  )
  const put = (e: Element): Element =>
    cleared.get(e) ?? { ...e, children: e.children.map((c) => (typeof c === 'string' ? c : put(c))) }
  return put(row)
}
const tag = (name: string, rows: number): string => `ao-each:${name}:${rows}`
export function eachOf(e: Element): Omit<Section, 'template'> | undefined {
  const match = e.name === 'w:sdt' ? /^ao-each:([A-Za-z][A-Za-z0-9_]{0,31}):(\d{1,3})$/.exec(tagOf(e) ?? '') : null
  return match === null ? undefined : { name: match[1] ?? '', was: [e], rows: Number(match[2]) }
}
export function sectionsIn(
  siblings: readonly Element[],
  kind: Kind,
): { readonly sections: readonly Section[]; readonly problems: readonly Problem[] } {
  const sections: Section[] = [],
    problems: Problem[] = []
  let open: { readonly name: string; readonly from: number } | undefined
  for (const [i, e] of siblings.entries()) {
    if (kind === 'blocks' && (e.name !== 'w:p' || !alone(e))) continue
    if (kind === 'rows' && e.name !== 'w:tr') continue
    for (const { opens, name } of allMarks(e)) {
      if (opens) {
        if (open !== undefined) problems.push({ at: e, says: `{{#${name}}} stands inside {{#${open.name}}}` })
        open ??= { name, from: i }
      } else if (open?.name === name) {
        const was = siblings.slice(open.from, i + 1)
        sections.push({ name, was, template: kind === 'blocks' ? was.slice(1, -1) : was.map(withoutMarks) })
        open = undefined
      } else problems.push({ at: e, says: `{{/${name}}} closes a section that is not open there` })
    }
  }
  const first = open === undefined ? undefined : siblings[open.from]
  if (open !== undefined && first !== undefined)
    problems.push({ at: first, says: `{{#${open.name}}} has no {{/${open.name}}} behind it` })
  return { sections, problems }
}
export function eachControl(
  { name }: Pick<Section, 'name'>,
  rows: readonly (readonly Element[])[],
  kind: Kind,
  ids: { readonly control: BlockId; readonly content: BlockId; readonly number: string; readonly next: () => BlockId },
): Element {
  const content = rows.flatMap((blocks) =>
    kind === 'blocks' && blocks.at(-1)?.name === 'w:tbl' ? [...blocks, bareParagraph(ids.next())] : blocks,
  )
  return withId(
    element('w:sdt', {}, [
      element('w:sdtPr', {}, [
        setting('w:alias', name),
        setting('w:tag', tag(name, rows.length)),
        setting('w:id', ids.number),
      ]),
      withId(
        element('w:sdtContent', {}, content.length === 0 && kind === 'blocks' ? [bareParagraph(ids.next())] : content),
        ids.content,
      ),
    ]),
    ids.control,
  )
}
const plain = (e: Element | undefined): readonly Element[] => (e === undefined ? [] : [e])
export const storedTemplate = (template: readonly Element[], table: Element | undefined): readonly Element[] =>
  table === undefined
    ? template
    : [element('w:tbl', {}, [...plain(child(table, 'w:tblPr')), ...plain(child(table, 'w:tblGrid')), ...template])]
export const templateOf = (stored: readonly Element[], kind: Kind): readonly Element[] =>
  kind === 'blocks' ? stored : stored.flatMap((t) => elementsOf(t).filter((e) => e.name === 'w:tr'))
