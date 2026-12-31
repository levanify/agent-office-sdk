import { Schema } from 'effect'
import { UserText, type ArtifactId, type Context } from '@office/core'
import {
  element,
  elementsOf,
  isElement,
  mapElements,
  withAttributes,
  withChild,
  withChildren,
  type Element,
} from '@office/ooxml'
import { addingPart, type DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { contentMark } from './encoding.ts'
import { layoutsOf } from './inherit.ts'
import type { ShapeId } from './ids.ts'
import { ownId } from './names.ts'
import { order } from './order.data.ts'
import { bytesPart, isEmbedded, keptXml, treeOf, treePart, withRenamedTargets, type Part } from './parts.ts'
import { kindOfRelation, readReference, referenceTo, referencesIn, relationTypes } from './relations.ts'
import { isShape } from './shape-tree.ts'
import { newName, newShapeId } from './targets.ts'

const shared = /^(image|audio|video)\//,
  stays = /presentationml\.(slideLayout|slideMaster|slide|notesMaster)\+xml|\.theme\+xml/
const beside = (path: string, name: string): string =>
  path.replace(
    /(-c\w+)?(\.\w+)?$/,
    (_, _before: string | undefined, ending: string | undefined) => `-c${name}${ending ?? ''}`,
  )
const sameBytes = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((x, i) => x === b[i])

const endings: ReadonlyMap<string, string> = new Map([
  ['image/png', 'png'],
  ['image/jpeg', 'jpeg'],
  ['image/gif', 'gif'],
  ['image/bmp', 'bmp'],
  ['image/tiff', 'tiff'],
  ['image/svg+xml', 'svg'],
  ['image/x-emf', 'emf'],
  ['image/x-wmf', 'wmf'],
])
export function placeMedia(
  deck: DeckReader,
  bytes: Uint8Array,
  type: string,
  ending = endings.get(type) ?? 'bin',
): { readonly path: string; readonly changes: readonly DeckChange[] } {
  for (const path of deck.paths) {
    const part = deck.part(path)
    if (part?.content.kind === 'bytes' && part.type === type && sameBytes(part.content.bytes, bytes))
      return { path, changes: [] }
  }
  const mark = contentMark(bytes)
  let path = `ppt/media/${mark}.${ending}`
  for (let n = 2; deck.part(path) !== undefined; n++) path = `ppt/media/${mark}-${n}.${ending}`
  return { path, changes: [addingPart(path, bytesPart(type, bytes))] }
}

export function partTargets(part: Part): readonly string[] {
  return [
    ...part.relations.filter((r) => !r.external).map((r) => r.target),
    ...(part.content.kind === 'tree' ? ownedBy(part.content.tree) : []),
  ]
}
export function renamedTargets(inside: readonly string[], renamed: ReadonlyMap<string, string>) {
  return inside.flatMap((from) => {
    const to = renamed.get(from)
    return to === undefined
      ? []
      : [{ from: Schema.decodeUnknownSync(UserText)(from), to: Schema.decodeUnknownSync(UserText)(to) }]
  })
}

export interface Carried {
  readonly changes: readonly DeckChange[]
  readonly renamed: ReadonlyMap<string, string>
}
export function carryParts(
  source: DeckReader,
  target: DeckReader,
  paths: readonly string[],
  context: Pick<Context, 'ids'>,
  origin?: ArtifactId,
): Carried {
  const renamed = new Map<string, string>(),
    changes: DeckChange[] = [],
    same = source === target
  const carry = (path: string): void => {
    const part = source.part(path)
    if (part === undefined || renamed.has(path) || stays.test(part.type)) return
    if (shared.test(part.type) || part.type === 'model/gltf-binary') {
      if (same || part.content.kind !== 'bytes') return
      const media = placeMedia(target, part.content.bytes, part.type, path.slice(path.lastIndexOf('.') + 1))
      renamed.set(path, media.path)
      if (!changes.some((c) => c.kind === 'addPart' && c.path === media.path)) changes.push(...media.changes)
      return
    }
    const next = beside(path, newName(context)),
      inside = partTargets(part)
    renamed.set(path, next)
    for (const to of inside) carry(to)
    if (same)
      changes.push({
        kind: 'copyPart',
        from: Schema.decodeUnknownSync(UserText)(path),
        path: Schema.decodeUnknownSync(UserText)(next),
        renamed: renamedTargets(inside, renamed),
      })
    else
      changes.push(
        addingPart(next, {
          ...part,
          from: isEmbedded(part) ? (part.from ?? origin) : undefined,
          relations: part.relations.map((r) => ({
            ...r,
            target: r.external ? r.target : (renamed.get(r.target) ?? r.target),
          })),
          content:
            part.content.kind === 'bytes'
              ? part.content
              : { kind: 'tree', tree: withRenamedTargets(part.content.tree, renamed), original: undefined },
        }),
      )
  }
  for (const path of paths) carry(path)
  return { changes, renamed }
}
export const ownedBy = (tree: Element): readonly string[] =>
  referencesIn(tree)
    .filter((r) => !r.external)
    .map((r) => r.target)

export interface Renewed {
  readonly tree: Element
  readonly named: ReadonlyMap<string, ShapeId>
}
export function withFreshIds(tree: Element, context: Pick<Context, 'ids'>): Renewed {
  const named = new Map<string, ShapeId>()
  const renewed = mapElements(tree, (e) => {
    if (!isShape(e)) return e
    const before = e.attributes[ownId],
      next = before === undefined ? undefined : newShapeId(context)
    if (before === undefined || next === undefined) return e
    named.set(before, next)
    return withAttributes(e, { [ownId]: next })
  })
  return { tree: renewed, named }
}
export const withoutJumps = (tree: Element): Element => {
  const jump = (e: Element): boolean => {
    const r = readReference(e.attributes['r:id'])
    return r !== undefined && !r.external && kindOfRelation(r.type) === 'slide'
  }
  return mapElements(tree, (e) =>
    e.children.some((c) => isElement(c) && jump(c))
      ? withChildren(
          e,
          e.children.filter((c) => !isElement(c) || !jump(c)),
        )
      : e,
  )
}

export function carryLayout(
  source: DeckReader,
  target: DeckReader,
  layoutPath: string,
  context: Pick<Context, 'ids'>,
): { readonly path: string; readonly changes: readonly DeckChange[] } {
  const name = layoutsOf(source).find((l) => l.path === layoutPath)?.name,
    there = layoutsOf(target).find((l) => l.name === name)
  if (there !== undefined) return { path: there.path, changes: [] }
  const masterPath = source.related(layoutPath, 'slideMaster') ?? '',
    themePath = source.related(masterPath, 'theme') ?? ''
  const layout = source.part(layoutPath),
    master = source.part(masterPath),
    theme = source.part(themePath),
    id = newName(context)
  const layoutTree = source.tree(layoutPath),
    masterTree = source.tree(masterPath),
    mainTree = target.tree(target.main)
  if (
    layout === undefined ||
    master === undefined ||
    theme === undefined ||
    layoutTree === undefined ||
    masterTree === undefined ||
    mainTree === undefined
  )
    throw new Error('That slide has no layout')
  const to = {
    layout: `ppt/slideLayouts/layout-${id}.xml`,
    master: `ppt/slideMasters/master-${id}.xml`,
    theme: `ppt/theme/theme-${id}.xml`,
  }
  const themeTree = treeOf(theme),
    media = carryParts(source, target, [...ownedBy(layoutTree), ...ownedBy(masterTree), ...ownedBy(themeTree)], context)
  const used = new Set(
    [mainTree, ...layoutsOf(target).map((l) => target.tree(l.master))].flatMap((t) =>
      t === undefined
        ? []
        : elementsOf(t)
            .filter((e) => e.name === 'p:sldLayoutIdLst' || e.name === 'p:sldMasterIdLst')
            .flatMap(elementsOf)
            .map((e) => Number(e.attributes['id'])),
    ),
  )
  let number = 2_147_483_648
  const free = (): number => {
    while (used.has(number)) number++
    used.add(number)
    return number
  }
  const masters = elementsOf(mainTree).find((e) => e.name === 'p:sldMasterIdLst') ?? element('p:sldMasterIdLst'),
    masterNumber = free()
  const onlyThis = withChild(
    withRenamedTargets(masterTree, media.renamed),
    element('p:sldLayoutIdLst', {}, [
      element('p:sldLayoutId', { id: free(), 'r:id': referenceTo(relationTypes.layout, to.layout) }),
    ]),
    order.master,
  )
  const relation = (type: string, path: string) =>
    [{ id: 'rId1', type, target: path, external: false, referenced: false }] as const
  const plain = (part: Part, tree: Element, relations: Part['relations']): Part => treePart(part.type, tree, relations)
  return {
    path: to.layout,
    changes: [
      ...media.changes,
      addingPart(to.theme, plain(theme, withRenamedTargets(themeTree, media.renamed), [])),
      addingPart(to.master, plain(master, onlyThis, relation(relationTypes.theme, to.theme))),
      addingPart(
        to.layout,
        plain(layout, withRenamedTargets(layoutTree, media.renamed), relation(relationTypes.master, to.master)),
      ),
      {
        kind: 'partXml',
        path: Schema.decodeUnknownSync(UserText)(target.main),
        xml: keptXml(
          withChild(
            mainTree,
            withChildren(masters, [
              ...masters.children,
              element('p:sldMasterId', { id: masterNumber, 'r:id': referenceTo(relationTypes.master, to.master) }),
            ]),
            order.presentation,
          ),
        ),
      },
    ],
  }
}
