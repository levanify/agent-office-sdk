import { isRefusal } from '@office/core'
import { child, element, type Element } from '@office/ooxml'
import { blocksFor } from './content-blocks.ts'
import type { BlockInput } from './content-input.ts'
import type { Making } from './making.ts'
import type { PageShape } from './measures.ts'
import { finishedParagraph, readParagraph, type TabStop } from './paragraph-format.ts'
import { declared } from './parts.ts'
import type { EdgeKind } from './section-changes.ts'
import { standardStyles } from './standard-styles.data.ts'
import { putting, type Invalid } from './targets.ts'
import { put, twips, withId, withProperties } from './tree.ts'

function withTabs(making: Making, p: Element, width: number): Element {
  const settings = child(p, 'w:pPr'), own = finishedParagraph(readParagraph(making.theme, settings)).tabs
  if (!making.doc.inline(p).text.includes('\t') || own.length > 0) return p
  const known = making.doc.formatting.paragraph(p).tabs, tabs: readonly Pick<TabStop, 'at'>[] = known.length > 0 ? known : (standardStyles.find((x) => x.id === 'Header')?.tabs ?? []).map(([at]) => ({ at })), middle = width / 2
  if (tabs.length === 2 && Math.abs((tabs[0]?.at ?? 0) - middle) < 1 && Math.abs((tabs[1]?.at ?? 0) - width) < 1) return p
  const stops = [...tabs.map(({ at }) => ({ at, kind: 'clear' })), { at: middle, kind: 'center' }, { at: width, kind: 'right' }].sort((a, b) => a.at - b.at)
  return withProperties(p, 'w:pPr', (s) => put(s, element('w:tabs', {}, stops.map(({ at, kind }) => element('w:tab', { 'w:val': kind, 'w:pos': twips(at) })))))
}
export function newEdge(making: Making, kind: EdgeKind, content: readonly BlockInput[], shape: PageShape): string | Invalid {
  const width = shape.width - shape.left - shape.right, inside = making.block(), path = making.part(kind, () => withId(element(kind === 'header' ? 'w:hdr' : 'w:ftr', declared('w', 'r')), inside)), style = kind === 'header' ? 'Header' : 'Footer', before = making.path
  making.enter(path)
  const named = making.standard(style), made = blocksFor(making, content.map((b) => ('paragraph' in b && b.named === undefined ? { ...b, named } : b)), { width, height: shape.height / 3 })
  making.enter(before)
  if (isRefusal(made)) return made
  const ended = made.at(-1)?.name === 'w:tbl' ? [...made, withId(element('w:p', {}, [element('w:pPr', {}, [element('w:pStyle', { 'w:val': named })])]), making.block())] : made
  making.later(putting({ inside, after: null }, ended.map((p) => (p.name === 'w:p' ? withTabs(making, p, width) : p))))
  return making.relationTo(kind, path)
}
