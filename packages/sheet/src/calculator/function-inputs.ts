import { fitsCount, takeAt } from './call.ts'
import type { Token } from './formula-tokens.ts'
import type { Tree } from './formula-tree.ts'
import { functionNamed } from './function-list.ts'
import { localWords } from './local-words.ts'

const isMark = (t: Token | undefined, text: string): boolean => t?.kind === 'mark' && t.text === text

function wantsFunction(called: string, at: number, count: number): boolean {
  if (called === 'LET') return at % 2 === 1 && at < count - 1
  if (called === 'MAP') return at > 0 && at === count - 1
  const f = functionNamed(called)
  return f === undefined
    ? called !== 'LAMBDA'
    : at < f.most && fitsCount(f, count) && takeAt(f, at).startsWith('lambda')
}
const stacks: ReadonlySet<string> = new Set(['HSTACK', 'VSTACK'])
export const functionIn = (tree: Tree | undefined): string | undefined =>
  tree?.kind === 'name' && tree.sheet === undefined ? functionNamed(tree.name.toUpperCase())?.name : undefined
export const functionGiven = (called: string, inputs: readonly Tree[], at: number): string | undefined =>
  wantsFunction(called, at, inputs.length) ? functionIn(inputs[at]) : undefined
export function functionsStacked(called: string, inputs: readonly Tree[], at: number): readonly Tree[] | undefined {
  const input = inputs[at]
  return input?.kind === 'call' &&
    stacks.has(input.name) &&
    called !== 'LET' &&
    wantsFunction(called, at, inputs.length) &&
    input.inputs.length > 0 &&
    input.inputs.every((one) => functionIn(one) !== undefined || (one.kind === 'call' && one.name === 'LAMBDA'))
    ? input.inputs
    : undefined
}
interface Around {
  readonly open: number
  readonly called: string
  readonly at: number
  readonly count: number
}
function around(tokens: readonly Token[], i: number): Around | undefined {
  let deep = 0,
    before = 0,
    after = 0,
    open = i - 1
  for (; open >= 0; open--) {
    const t = tokens[open]
    if (isMark(t, ')') || isMark(t, '}')) deep++
    else if (isMark(t, '(') || isMark(t, '{')) {
      if (deep === 0) break
      deep--
    } else if (deep === 0 && isMark(t, ',')) before++
  }
  deep = 0
  for (let end = i + 1; end < tokens.length; end++) {
    const t = tokens[end]
    if (isMark(t, '(') || isMark(t, '{')) deep++
    else if (isMark(t, ')') || isMark(t, '}')) {
      if (deep === 0) break
      deep--
    } else if (deep === 0 && isMark(t, ',')) after++
  }
  const called = tokens[open - 1]
  return called?.kind === 'word' && called.called && called.sheet === undefined
    ? { open, called: called.text, at: before, count: before + after + 1 }
    : undefined
}
export function functionWords(
  tokens: readonly Token[],
  hasName: (name: string) => boolean,
): ReadonlyMap<number, string> {
  const found = new Map<number, string>(),
    solid = tokens.filter((t) => t.kind !== 'space'),
    local = localWords(solid)
  for (const [i, t] of solid.entries()) {
    if (t.kind !== 'word' || t.called || t.sheet !== undefined || local[i]?.isLocal === true) continue
    const f = functionNamed(t.text.toUpperCase()),
      starts = isMark(solid[i - 1], '(') || isMark(solid[i - 1], ','),
      ends = isMark(solid[i + 1], ')') || isMark(solid[i + 1], ',')
    if (f === undefined || !starts || !ends || hasName(t.text)) continue
    const near = around(solid, i),
      place = near !== undefined && stacks.has(near.called) ? around(solid, near.open - 1) : near
    if (place !== undefined && wantsFunction(place.called, place.at, place.count)) found.set(tokens.indexOf(t), f.name)
  }
  return found
}
