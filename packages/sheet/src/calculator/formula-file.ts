import type { Formula } from '../model/cell.ts'
import { laterFunctions, sheetFunctions } from './later-functions.data.ts'
import { functionWords } from './function-inputs.ts'
import { closeOf, type Token } from './formula-tokens.ts'
import { localWords } from './local-words.ts'
import { readTableWords, writeTableWords } from './table-words.ts'

const fileName = (name: string): string =>
  sheetFunctions.has(name) ? `_xlfn._xlws.${name}` : laterFunctions.has(name) ? `_xlfn.${name}` : name
const isMark = (t: Token | undefined, text: string): boolean => t?.kind === 'mark' && t.text === text
const opening = (name: string): readonly Token[] => [
  { kind: 'word', text: name, sheet: undefined, called: true },
  { kind: 'mark', text: '(' },
]

export function fileTokens(
  tokens: readonly Token[],
  kind: Formula['kind'],
  hasName: (name: string) => boolean,
): readonly Token[] {
  const called = withCalls(tokens, kind),
    given = functionWords(called, hasName)
  return named(called).map((t, i) => {
    const f = given.get(i)
    if (f !== undefined && t.kind === 'word') return { ...t, text: `_xleta.${f}` }
    if (t.kind === 'word' && t.called && t.sheet === undefined) return { ...t, text: fileName(t.text) }
    return t.kind === 'table' ? { ...t, text: writeTableWords(readTableWords(t.text), 'file').slice(1, -1) } : t
  })
}
function withCalls(tokens: readonly Token[], kind: Formula['kind']): readonly Token[] {
  const at = tokens.findIndex((t) => isMark(t, '#') || isMark(t, '@'))
  if (at < 0) return tokens
  if (isMark(tokens[at], '#')) {
    const from = operandStart(tokens, at - 1)
    return [
      ...tokens.slice(0, from),
      ...opening('_xlfn.ANCHORARRAY'),
      ...withCalls(tokens.slice(from, at), kind),
      { kind: 'mark', text: ')' },
      ...withCalls(tokens.slice(at + 1), kind),
    ]
  }
  const end = operandEnd(tokens, at + 1),
    inside = withCalls(tokens.slice(at + 1, end), kind),
    rest = withCalls(tokens.slice(end), kind)
  return kind === 'plain'
    ? [...tokens.slice(0, at), ...inside, ...rest]
    : [...tokens.slice(0, at), ...opening('_xlfn.SINGLE'), ...inside, { kind: 'mark', text: ')' }, ...rest]
}
function operandStart(tokens: readonly Token[], last: number): number {
  if (!isMark(tokens[last], ')')) return Math.max(0, last)
  let deep = 0,
    at = last
  for (; at >= 0; at--) {
    if (isMark(tokens[at], ')')) deep++
    else if (isMark(tokens[at], '(') && --deep === 0) break
  }
  const before = tokens[at - 1]
  return Math.max(0, before?.kind === 'word' && before.called ? at - 1 : at)
}
function operandEnd(tokens: readonly Token[], first: number): number {
  const t = tokens[first]
  let end =
    t?.kind === 'word' && t.called
      ? closeOf(tokens, first + 1) + 1
      : isMark(t, '(')
        ? closeOf(tokens, first) + 1
        : first + 1
  while (isMark(tokens[end], '#')) end++
  return isMark(tokens[end], ':') ? operandEnd(tokens, end + 1) : end
}
function named(tokens: readonly Token[]): readonly Token[] {
  const local = localWords(tokens)
  return tokens.map((t, i) =>
    t.kind === 'table' && t.table === '' && local[i]?.isLocal === true
      ? { kind: 'word', text: `_xlop.${t.text}`, sheet: undefined, called: false }
      : t.kind === 'word' && local[i]?.isLocal === true && !t.text.startsWith('_xlpm.')
        ? { ...t, text: `_xlpm.${t.text}` }
        : t,
  )
}
