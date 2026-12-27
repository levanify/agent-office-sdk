import type { BesideCells } from '../model/beside-cells.ts'
import { functionNamed } from './function-list.ts'
import type { Tree } from './formula-tree.ts'

export type Mention = Extract<Tree, { readonly kind: 'name' | 'spot' | 'table' }>
const partsOf = (tree: Tree): readonly Tree[] => {
  switch (tree.kind) {
    case 'value':
    case 'omitted':
    case 'array':
    case 'reference':
    case 'spot':
    case 'table':
    case 'name':
      return []
    case 'group':
    case 'spilled':
    case 'single':
    case 'minus':
    case 'plus':
    case 'percent':
      return [tree.of]
    case 'range':
    case 'intersection':
    case 'union':
      return tree.of
    case 'operation':
      return [tree.first, ...tree.rest.map((r) => r.right)]
    case 'apply':
      return [tree.what, ...tree.inputs]
    case 'call':
      return tree.inputs
  }
}
export const depthOf = (tree: Tree): number =>
  1 + partsOf(tree).reduce((most, part) => Math.max(most, depthOf(part)), 0)
export const asksIn = (tree: Tree): readonly BesideCells[] => [
  ...new Set([
    ...(tree.kind === 'call' ? (functionNamed(tree.name)?.asks ?? []) : []),
    ...partsOf(tree).flatMap(asksIn),
  ]),
]
export const bindsWords = (tree: Tree): boolean =>
  (tree.kind === 'call' && (tree.name === 'LET' || tree.name === 'LAMBDA')) || partsOf(tree).some(bindsWords)
const called = (tree: Tree): readonly Mention[] =>
  tree.kind === 'call' && tree.name !== 'LET' && tree.name !== 'LAMBDA' && functionNamed(tree.name) === undefined
    ? [{ kind: 'name', name: tree.name, sheet: undefined }]
    : []
export const mentionsIn = (tree: Tree): readonly Mention[] => [
  ...(tree.kind === 'name' || tree.kind === 'spot' || tree.kind === 'table' ? [tree] : called(tree)),
  ...partsOf(tree).flatMap(mentionsIn),
]
export const pointsElsewhere = (tree: Tree): boolean =>
  tree.kind === 'range' ||
  tree.kind === 'spilled' ||
  (tree.kind === 'call' && functionNamed(tree.name)?.looks === 'elsewhere') ||
  partsOf(tree).some(pointsElsewhere)
export const readsNames = (tree: Tree): boolean =>
  ((tree.kind === 'call' || tree.kind === 'name') && tree.name.toUpperCase() === 'INDIRECT') ||
  partsOf(tree).some(readsNames)
export const looksUp = (tree: Tree): readonly Tree[] => {
  if (
    tree.kind === 'spot' ||
    tree.kind === 'table' ||
    tree.kind === 'name' ||
    tree.kind === 'spilled' ||
    tree.kind === 'range'
  )
    return [tree]
  const inner = (tree.kind === 'apply' ? tree.inputs : partsOf(tree)).flatMap(looksUp)
  return tree.kind === 'call' && functionNamed(tree.name)?.looks === 'elsewhere' ? [tree, ...inner] : inner
}
