import { Schema } from 'effect'
import { isRefusal, UserText, refuse, type Refusal } from '@office/core'
import { child, childrenOf, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import { addingPart, type DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { namespaces } from './names.ts'
import { keptXml, treePart } from './parts.ts'
import { relationTypes } from './relations.ts'
import { financeStyle, officeStyle } from './office-table-style.ts'
import { officeTableStyles } from './office-table-styles.data.ts'
import { tableIn } from './table-ids.ts'
import { freeRelation } from './notes.ts'

export const usedStyle = (table: Element): string | undefined => {
  const id = elementsOf(child(table, 'a:tblPr') ?? table).find((e) => e.name === 'a:tableStyleId')?.children[0]
  return typeof id === 'string' ? id.trim() : undefined
}
export const stylesOf = (deck: Pick<DeckReader, 'tree' | 'related' | 'main'>): readonly Element[] =>
  childrenOf(deck.tree(deck.related(deck.main, 'tableStyles') ?? ''), 'a:tblStyle')
export function carriedTableStyles(
  deck: DeckReader,
  source: DeckReader,
  shapes: readonly Element[],
): readonly DeckChange[] {
  const here = new Set(stylesOf(deck).map((s) => s.attributes['styleId'])),
    wanted = new Set(
      shapes.flatMap((s) => {
        const table = tableIn(s),
          id = table === undefined ? undefined : usedStyle(table)
        return id === undefined || here.has(id) ? [] : [id]
      }),
    )
  return addedStyles(
    deck,
    stylesOf(source).filter((s) => wanted.has(s.attributes['styleId'] ?? '')),
  )
}
const factoryStyle = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}'
export function usualStyle(deck: DeckReader): string {
  const own = deck.tree(deck.related(deck.main, 'tableStyles') ?? '')?.attributes['def']
  return own === undefined || own.toUpperCase() === factoryStyle || isRefusal(styleNamed(deck, own))
    ? financeStyle
    : own
}
export function styleNamed(
  deck: DeckReader,
  name: string,
): { readonly id: string; readonly changes: readonly DeckChange[] } | Refusal<'invalid'> {
  const here = stylesOf(deck).find(
      (s) => s.attributes['styleId'] === name || s.attributes['styleName']?.toLowerCase() === name.toLowerCase(),
    ),
    ours = here === undefined ? officeStyle(name) : undefined
  if (here !== undefined) return { id: here.attributes['styleId'] ?? '', changes: [] }
  const sameId =
    ours === undefined ? undefined : stylesOf(deck).find((s) => s.attributes['styleId'] === ours.attributes['styleId'])
  if (sameId !== undefined) return { id: sameId.attributes['styleId'] ?? '', changes: [] }
  return ours === undefined
    ? refuse(
        'invalid',
        `There is no table style "${name}". There are: ${[...new Set([...stylesOf(deck).map((s) => s.attributes['styleName'] ?? ''), ...officeTableStyles.map(([n]) => n)])].join(', ')}`,
      )
    : { id: ours.attributes['styleId'] ?? '', changes: addedStyles(deck, [ours]) }
}
function addedStyles(deck: DeckReader, add: readonly Element[]): readonly DeckChange[] {
  const path = deck.related(deck.main, 'tableStyles'),
    tree = path === undefined ? undefined : deck.tree(path)
  if (add.length === 0) return []
  if (path !== undefined && tree !== undefined)
    return [
      {
        kind: 'partXml',
        path: Schema.decodeUnknownSync(UserText)(path),
        xml: keptXml(withChildren(tree, [...tree.children, ...add])),
      },
    ]
  const next = 'ppt/tableStyles.xml',
    list = element('a:tblStyleLst', { 'xmlns:a': namespaces.a, def: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}' }, add)
  return [
    addingPart(next, treePart('application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml', list)),
    {
      kind: 'relate',
      path: Schema.decodeUnknownSync(UserText)(deck.main),
      relation: Schema.decodeUnknownSync(UserText)(freeRelation(deck, deck.main)),
      type: Schema.decodeUnknownSync(UserText)(relationTypes.tableStyles),
      target: Schema.decodeUnknownSync(UserText)(next),
    },
  ]
}
