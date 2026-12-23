import { elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { Section } from '../model/flow.ts'
import { idOf, switchOf } from '../model/tree.ts'
import {
  edgePath,
  evenPages,
  hasEdge,
  pageNumbering,
  type EdgePages,
  type PageNumbering,
} from '../model/section-changes.ts'

export interface EdgeSaid {
  readonly own: boolean
  readonly follows: boolean
  readonly text: string
  readonly first: string | undefined
  readonly kept: readonly { readonly paragraph: string }[]
}
export interface EdgeFacts {
  readonly header: Sided
  readonly footer: Sided
  readonly count: number
  readonly look: PageNumbering['look']
  readonly start: number | undefined
}
interface Sided {
  readonly others: EdgeSaid
  readonly first: EdgeSaid
  readonly even: EdgeSaid
}
const none: Readonly<EdgeSaid> = { own: false, follows: false, text: '', first: undefined, kept: [] }
function edgeAt(doc: DocReader, section: Section, kind: 'header' | 'footer', pages: EdgePages): EdgeSaid {
  if (
    (pages === 'first' && switchOf(section.properties, 'w:titlePg') !== true) ||
    (pages === 'even' && !evenPages(doc))
  )
    return none
  const path = edgePath(doc, section, kind, pages),
    blocks: readonly Element[] = path === undefined ? [] : (doc.story(path)?.blocks ?? []),
    paragraphs = blocks.flatMap((b) => doc.paragraphsOf(b)),
    [head] = paragraphs
  const plain =
    blocks.every((b) => b.name === 'w:p' && elementsOf(b).every((e) => e.name === 'w:pPr' || e.name === 'w:r')) &&
    !blocks.some((b) => {
      const { fields, objects } = doc.holds(b)
      return fields || objects
    })
  return path === undefined
    ? none
    : {
        own: true,
        follows: section.number > 1 && !hasEdge(section.properties, kind, pages),
        text: paragraphs
          .map((p) => doc.inline(p).text.replaceAll('\uFFFC', ''))
          .join(' ')
          .trim(),
        first: head === undefined ? undefined : idOf(head),
        kept: plain
          ? paragraphs
              .map((p) => doc.inline(p).text)
              .filter((t) => t.trim() !== '')
              .map((paragraph) => ({ paragraph }))
          : [],
      }
}
export function edgesOf(doc: DocReader, number: number): EdgeFacts {
  const section = doc.sections.find((s) => s.number === number) ?? doc.sections.at(-1),
    all = (kind: 'header' | 'footer'): Sided =>
      section === undefined
        ? { others: none, first: none, even: none }
        : {
            others: edgeAt(doc, section, kind, 'default'),
            first: edgeAt(doc, section, kind, 'first'),
            even: edgeAt(doc, section, kind, 'even'),
          }
  const { look, start } = pageNumbering(section?.properties)
  return { header: all('header'), footer: all('footer'), count: doc.sections.length, look, start }
}
