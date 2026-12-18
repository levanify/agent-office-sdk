import type { Token } from './formula-tokens.ts'

export interface LocalWord { readonly isLocal: boolean; readonly known: ReadonlySet<string> }
interface Opened { readonly makes: 'let' | 'lambda' | undefined; readonly known: ReadonlySet<string>; readonly input: number; readonly coming: string | undefined }
const nothing: ReadonlySet<string> = new Set()
const outside: Opened = { makes: undefined, known: nothing, input: 0, coming: undefined }
const isMark = (t: Token | undefined, text: string): boolean => t?.kind === 'mark' && t.text === text
const maker = (t: Token | undefined): Opened['makes'] => (t?.kind !== 'word' || !t.called || t.sheet !== undefined ? undefined : t.text.toUpperCase() === 'LET' ? 'let' : t.text.toUpperCase() === 'LAMBDA' ? 'lambda' : undefined)
function wordOf(t: Token): string | undefined {
  if (t.kind === 'table') return t.table === '' ? t.text.toLowerCase() : undefined
  return t.kind === 'word' && !t.called && t.sheet === undefined ? t.text.toLowerCase() : undefined
}
export const makesWords = (tokens: readonly Token[]): boolean => tokens.some((t) => maker(t) !== undefined)
export function localWords(tokens: readonly Token[]): readonly LocalWord[] {
  if (!makesWords(tokens)) return tokens.map(() => ({ isLocal: false, known: nothing }))
  const solid = tokens.flatMap((t, i) => (t.kind === 'space' ? [] : [i])), open: Opened[] = [], said: LocalWord[] = tokens.map(() => ({ isLocal: false, known: nothing }))
  for (const [n, i] of solid.entries()) {
    const t = tokens[i], before = tokens[solid[n - 1] ?? -1], after = tokens[solid[n + 1] ?? -1], here = open.at(-1) ?? outside
    if (t === undefined) continue
    if (isMark(t, '(') || isMark(t, '{')) open.push({ ...outside, makes: isMark(t, '(') ? maker(before) : undefined, known: here.known })
    else if (isMark(t, ')') || isMark(t, '}')) open.pop()
    else if (isMark(t, ',') && here.makes !== undefined) {
      const ready = here.coming !== undefined && (here.makes === 'lambda' || here.input % 2 === 1)
      open[open.length - 1] = { makes: here.makes, input: here.input + 1, known: ready && here.coming !== undefined ? new Set([...here.known, here.coming]) : here.known, coming: ready ? undefined : here.coming }
    }
    const word = wordOf(t), makes = word !== undefined && here.makes !== undefined && (here.makes === 'lambda' || here.input % 2 === 0) && (isMark(before, '(') || isMark(before, ',')) && isMark(after, ',')
    if (makes) open[open.length - 1] = { ...here, coming: word }
    said[i] = { isLocal: makes || t.kind === 'word' && t.sheet === undefined && here.known.has(t.text.toLowerCase()), known: here.known }
  }
  return said
}
