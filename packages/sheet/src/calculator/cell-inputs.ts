import { cellInputs, mayGiveCells, type CellPlace } from './cell-inputs.data.ts'
import { firstFunctions } from './first-functions.data.ts'
import { Unreadable, type Token } from './formula-tokens.ts'
import { treeFrom, type Tree } from './formula-tree.ts'
import { laterFunctions, sheetFunctions } from './later-functions.data.ts'

const needsCells: Readonly<Record<CellPlace, (at: number) => boolean>> = {
  first: (at) => at === 0,
  second: (at) => at === 1,
  'first and third': (at) => at === 0 || at === 2,
  'every other': (at) => at % 2 === 0,
  'first, then every other': (at) => at === 0 || at % 2 === 1,
  'after first': (at) => at > 0,
  'after fourth': (at) => at > 3,
}
const known = (name: string): boolean =>
  firstFunctions.has(name) || laterFunctions.has(name) || sheetFunctions.has(name)

function givesCells(tree: Tree): boolean {
  switch (tree.kind) {
    case 'value':
      return typeof tree.value === 'object' && tree.value?.error === '#REF!'
    case 'omitted':
    case 'array':
    case 'operation':
    case 'minus':
    case 'plus':
    case 'percent':
      return false
    case 'group':
      return givesCells(tree.of)
    case 'call':
      return mayGiveCells.has(tree.name) || !known(tree.name)
    case 'reference':
    case 'spot':
    case 'name':
    case 'table':
    case 'range':
    case 'intersection':
    case 'union':
    case 'spilled':
    case 'single':
    case 'apply':
      return true
  }
}
function joinsOnlyCells(tree: Tree): boolean {
  switch (tree.kind) {
    case 'range':
    case 'intersection':
    case 'union':
      return tree.of.every((one) => givesCells(one) && joinsOnlyCells(one))
    case 'spilled':
      return givesCells(tree.of) && joinsOnlyCells(tree.of)
    case 'group':
    case 'single':
    case 'minus':
    case 'plus':
    case 'percent':
      return joinsOnlyCells(tree.of)
    case 'operation':
      return joinsOnlyCells(tree.first) && tree.rest.every(({ right }) => joinsOnlyCells(right))
    case 'call':
      return tree.inputs.every(joinsOnlyCells)
    case 'apply':
      return joinsOnlyCells(tree.what) && tree.inputs.every(joinsOnlyCells)
    case 'value':
    case 'omitted':
    case 'array':
    case 'reference':
    case 'spot':
    case 'name':
    case 'table':
      return true
  }
}
function holds(tokens: readonly Token[], wanted: (tree: Tree) => boolean): boolean {
  try {
    return wanted(treeFrom(tokens))
  } catch (problem) {
    if (problem instanceof Unreadable) return true
    throw problem
  }
}
const joins = (tokens: readonly Token[]): boolean =>
  tokens.some((token, at) => {
    if (token.kind === 'space') return true
    if (token.kind !== 'mark') return false
    const before = tokens[at - 1]
    return (
      token.text === ':' || token.text === '#' || (token.text === '(' && !(before?.kind === 'word' && before.called))
    )
  })
export const excelJoins = (tokens: readonly Token[]): boolean => !joins(tokens) || holds(tokens, joinsOnlyCells)
export function wrongCellInput(name: string, inputs: readonly (readonly Token[])[]): number | undefined {
  const place = cellInputs.get(name)
  if (place === undefined) return undefined
  const needs = needsCells[place]
  const wrong = inputs.findIndex(
    (tokens, at) => needs(at) && (tokens.every((t) => t.kind === 'space') || !holds(tokens, givesCells)),
  )
  return wrong < 0 ? undefined : wrong
}
