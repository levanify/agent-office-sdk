import { element, elementsOf, child, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { paragraphsIn } from './flow.ts'
import { readInline } from './inline.ts'
import { keysIn } from './placeholders.ts'
import { setting, valueOf } from './tree.ts'

const library = 'Agent Office'
export const kinds = { sections: 'Agent Office sections', data: 'Agent Office data' } as const
export interface Fragment {
  readonly name: string
  readonly part: Element
  readonly blocks: readonly Element[]
}
export function fragmentsIn(doc: DocReader, category: string = library): readonly Fragment[] {
  const path = doc.related('glossary'),
    tree = path === undefined ? undefined : doc.tree(path)
  return (tree === undefined ? [] : elementsOf(tree))
    .flatMap((part): readonly Fragment[] => {
      const about = child(part, 'w:docPartPr'),
        name = valueOf(about, 'w:name'),
        body = child(part, 'w:docPartBody')
      return valueOf(child(about, 'w:category'), 'w:name') !== category || name === undefined || body === undefined
        ? []
        : [{ name, part, blocks: elementsOf(body) }]
    })
    .sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0))
}
export const fragmentPart = (name: string, blocks: readonly Element[], category: string = library): Element =>
  element('w:docPart', {}, [
    element('w:docPartPr', {}, [
      setting('w:name', name),
      element('w:category', {}, [setting('w:name', category), setting('w:gallery', 'docParts')]),
      element('w:behaviors', {}, [setting('w:behavior', 'content')]),
    ]),
    element('w:docPartBody', {}, blocks),
  ])
export const textsOf = (blocks: readonly Element[]): readonly string[] =>
  [...paragraphsIn(blocks)].map((p) => readInline(p).text)
export function aboutFragment({ name, blocks }: Fragment) {
  return {
    text: textsOf(blocks).join('\n').replaceAll('\v', '\n'),
    fragment: {
      name,
      parameters: [...keysIn(blocks)].sort(),
      blocks: blocks.length,
    },
  }
}
