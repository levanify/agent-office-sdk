import { functionNamed } from './function-list.ts'
import type { Tree } from './formula-tree.ts'

export type Mention = Extract<Tree, { readonly kind: 'name' | 'spot' | 'table' }>
const partsOf = (tree: Tree): readonly Tree[] => {
  switch (tree.kind) {
    case 'value': case 'omitted': case 'array': case 'reference': case 'spot': case 'table': case 'name': return []
    case 'group': case 'spilled': case 'single': case 'minus': case 'plus': case 'percent': return [tree.of]
    case 'range': case 'intersection': case 'union': case 'operation': return [tree.left, tree.right]
    case 'apply': return [tree.what, ...tree.inputs]
    case 'call': return tree.inputs
  }
}
export const bindsWords = (tree: Tree): boolean => tree.kind === 'call' && (tree.name === 'LET' || tree.name === 'LAMBDA') || partsOf(tree).some(bindsWords)
const called = (tree: Tree): readonly Mention[] => tree.kind === 'call' && tree.name !== 'LET' && tree.name !== 'LAMBDA' && functionNamed(tree.name) === undefined ? [{ kind: 'name', name: tree.name, sheet: undefined }] : []
export const mentionsIn = (tree: Tree): readonly Mention[] => [...(tree.kind === 'name' || tree.kind === 'spot' || tree.kind === 'table' ? [tree] : called(tree)), ...partsOf(tree).flatMap(mentionsIn)]
export const pointsElsewhere = (tree: Tree): boolean => tree.kind === 'range' || tree.kind === 'spilled' || tree.kind === 'call' && functionNamed(tree.name)?.looks === 'elsewhere' || partsOf(tree).some(pointsElsewhere)
export const looksUp = (tree: Tree): readonly Tree[] => {
  switch (tree.kind) {
    case 'spot': case 'table': case 'name': case 'spilled': case 'range': return [tree]
    case 'call': return functionNamed(tree.name)?.looks === 'elsewhere' ? [tree, ...tree.inputs.flatMap(looksUp)] : tree.inputs.flatMap(looksUp)
    case 'apply': return tree.inputs.flatMap(looksUp)
    default: return partsOf(tree).flatMap(looksUp)
  }
}
