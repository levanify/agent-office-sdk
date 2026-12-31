import { Schema } from 'effect'
import { placeFrom, UserText, type Context, type Touch } from '@office/core'
import { child, element, isElement, withAttributes, withChildren, type Element } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import { placeholderType } from './inherit.ts'
import { ownId } from './names.ts'
import { keptXml, readKept } from './parts.ts'
import { mapTree, shapeElements, treeRoot } from './shape-tree.ts'
import { placeholderOf } from './shapes.ts'
import { paragraphsOf } from './text-body.ts'

export type NoteParagraph = Extract<DeckChange, { readonly kind: 'noteParagraph' }>
export const isNotesBody = (shape: Element): boolean => {
  const ph = placeholderOf(shape)
  return ph !== undefined && placeholderType(ph) === 'body'
}
export const notesShape = (tree: Element | undefined): Element | undefined =>
  shapeElements(treeRoot(tree)).find(isNotesBody)
const idOf = (paragraph: Element | undefined): UserText | undefined => {
  const id = paragraph?.attributes[ownId]
  return id === undefined ? undefined : Schema.decodeUnknownSync(UserText)(id)
}
const paragraphsIn = (tree: Element | undefined): readonly Element[] =>
  paragraphsOf(child(notesShape(tree), 'p:txBody'))
export const areNamed = (body: Element): boolean => {
  const all = paragraphsOf(body)
  return all.length > 0 && all.every((p) => idOf(p) !== undefined)
}

function changeParagraphList(tree: Element, change: (all: readonly Element[]) => readonly Element[]): Element {
  const shape = notesShape(tree)
  const within = (body: Element): Element => {
    const first = body.children.findIndex((c) => isElement(c) && c.name === 'a:p')
    return first < 0
      ? body
      : withChildren(body, [
          ...body.children.slice(0, first),
          ...change(paragraphsOf(body)),
          ...body.children.slice(first).filter((c) => !isElement(c) || c.name !== 'a:p'),
        ])
  }
  return mapTree(tree, (root) =>
    withChildren(
      root,
      root.children.map((c) =>
        !isElement(c) || c !== shape
          ? c
          : withChildren(
              c,
              c.children.map((b) => (isElement(b) && b.name === 'p:txBody' ? within(b) : b)),
            ),
      ),
    ),
  )
}
export function withNoteIds(tree: Element): Element {
  const used = new Set(paragraphsIn(tree).flatMap((p) => idOf(p) ?? []))
  let number = 0
  const free = (): string => {
    do number++
    while (used.has(Schema.decodeUnknownSync(UserText)(`n_${number}`)))
    return `n_${number}`
  }
  return paragraphsIn(tree).every((p) => idOf(p) !== undefined)
    ? tree
    : changeParagraphList(tree, (all) =>
        all.map((p) => (idOf(p) === undefined ? withAttributes(p, { [ownId]: free() }) : p)),
      )
}
export function paragraphChanges(
  path: UserText,
  before: Element,
  after: Element,
  context: Pick<Context, 'ids'>,
): readonly DeckChange[] {
  const old = new Map(paragraphsOf(before).map((p) => [idOf(p), p])),
    stays = new Set(paragraphsOf(after).map(idOf)),
    changes: DeckChange[] = [],
    placed = new Set<string>()
  let last: UserText = Schema.decodeUnknownSync(UserText)('start')
  for (const p of paragraphsOf(after)) {
    const own = idOf(p),
      id =
        own !== undefined && !placed.has(own)
          ? own
          : Schema.decodeUnknownSync(UserText)(`n_${context.ids.next().replace(/[^0-9A-Za-z]/g, '')}`)
    placed.add(id)
    if (old.get(id) !== p)
      changes.push({
        kind: 'noteParagraph',
        path,
        paragraph: id,
        after: last,
        xml: keptXml(withAttributes(p, { [ownId]: id })),
      })
    last = id
  }
  return [
    ...changes,
    ...[...old.keys()].flatMap((id): readonly DeckChange[] =>
      id === undefined || stays.has(id) ? [] : [{ kind: 'noteParagraph', path, paragraph: id }],
    ),
  ]
}
export function applyParagraph(
  tree: Element,
  change: NoteParagraph,
): { readonly tree: Element; readonly back: NoteParagraph } | undefined {
  const all = paragraphsIn(tree),
    at = all.findIndex((p) => idOf(p) === change.paragraph),
    was = all[at],
    next = change.xml === undefined ? undefined : readKept(change.xml),
    common = { kind: 'noteParagraph', path: change.path, paragraph: change.paragraph } as const
  if (was === undefined && next === undefined) return undefined
  const spot = change.after === 'start' ? 0 : all.findIndex((p) => idOf(p) === change.after) + 1
  const list =
    was !== undefined
      ? all.flatMap((p) => (p !== was ? [p] : next === undefined ? [] : [next]))
      : next === undefined
        ? all
        : [...all.slice(0, spot), next, ...all.slice(spot)]
  const back: NoteParagraph =
    was === undefined
      ? common
      : { ...common, after: idOf(all[at - 1]) ?? Schema.decodeUnknownSync(UserText)('start'), xml: keptXml(was) }
  return {
    tree: changeParagraphList(tree, () => (list.length === 0 ? [element('a:p', { [ownId]: 'n_0' })] : list)),
    back,
  }
}
export const hasParagraph = (tree: Element | undefined, id: string): boolean =>
  paragraphsIn(tree).some((p) => idOf(p) === id)
export function paragraphTouches(
  slide: string,
  tree: Element | undefined,
  { paragraph, after, xml }: NoteParagraph,
): readonly Touch[] {
  const at = (...rest: readonly string[]) => placeFrom([slide, 'notes', ...rest].join('/'))
  if (xml === undefined) return [{ writes: at(paragraph), what: 'existence' }]
  if (hasParagraph(tree, paragraph) || after === undefined) return [{ writes: at(paragraph), what: 'content' }]
  return [
    { writes: at(paragraph), what: 'existence' },
    { uses: at(after), what: 'existence' },
    { writes: at(after, 'next'), what: 'format' },
  ]
}
