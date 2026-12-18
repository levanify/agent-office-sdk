import type { Scalar } from '../model/cell.ts'
import { compareText } from '@office/draw'
import { leftover, sameWords } from './comparing.ts'
import { numberIn } from './typed-number.ts'
import { isFailure } from './value.ts'

export type Fits = (value: Scalar) => boolean
const special = /[.*+?^${}()|[\]\\]/
export const hasWildcard = (text: string): boolean => /[*?~]/.test(text)
export function wildcard(pattern: string, where: 'whole' | 'inside' = 'whole'): RegExp {
  let source = ''
  for (let i = 0; i < pattern.length; i++) {
    const c = pattern[i] ?? '', next = pattern[i + 1]
    const literal = c === '~' && next !== undefined ? next : c
    if (c === '~' && next !== undefined) i++
    if (literal === c && c === '*') source += '[\\s\\S]*'
    else if (literal === c && c === '?') source += '[\\s\\S]'
    else source += special.test(literal) ? `\\${literal}` : literal
  }
  return new RegExp(where === 'whole' ? `^${source}$` : source, 'i')
}
const orders = { '=': (d: number) => d === 0, '<>': (d: number) => d !== 0, '<': (d: number) => d < 0, '>': (d: number) => d > 0, '<=': (d: number) => d <= 0, '>=': (d: number) => d >= 0 } as const
const orderIn = (text: string): keyof typeof orders | undefined => (/^(<>|<=|>=)/.test(text) ? text.startsWith('<>') ? '<>' : text.startsWith('<=') ? '<=' : '>=' : text.startsWith('=') ? '=' : text.startsWith('<') ? '<' : text.startsWith('>') ? '>' : undefined)

export interface Judge { readonly fits: Fits; readonly numbers: 'none' | 'lower' | 'higher' | { readonly around: number }; readonly texts: 'none' | 'each' | { readonly words: string } | { readonly reading: number }; readonly turned: boolean }
const judge = (fits: Fits, { numbers = 'none', texts = 'none', turned = false }: Partial<Judge> = {}): Judge => ({ fits, numbers, texts, turned })
export function criterion(wanted: Scalar, date1904 = false): Judge {
  if (isFailure(wanted)) return judge((v) => isFailure(v) && v.error === wanted.error)
  if (typeof wanted === 'boolean') return judge((v) => v === wanted)
  if (typeof wanted !== 'string') { const n = wanted ?? 0; return judge((v) => typeof v === 'number' ? leftover(v, n, v - n) === 0 : typeof v === 'string' && numberIn(v, { date1904 }) === n, { numbers: { around: n }, texts: { reading: n } }) }
  const said = orderIn(wanted), order = said ?? '=', text = said === undefined ? wanted : wanted.slice(said.length), by = orders[order], turned = order === '<>', numbers = order === '<' || order === '<=' ? 'lower' : order === '>' || order === '>=' ? 'higher' : undefined
  const n = text.trim() === '' ? undefined : numberIn(text, { date1904 })
  if (n !== undefined) return judge((v) => typeof v === 'number' ? by(v - n) : turned ? !(typeof v === 'string' && numberIn(v, { date1904 }) === n) : order === '=' && typeof v === 'string' && numberIn(v, { date1904 }) === n, { numbers: numbers ?? { around: n }, texts: numbers === undefined ? { reading: n } : 'none', turned })
  if (text === '') return judge(order === '=' ? said === undefined ? (v) => v === null || v === '' : (v) => v === null : turned ? (v) => v !== null : () => false, { texts: said === undefined ? { words: '' } : 'none', turned })
  const lower = text.toLowerCase()
  if (lower === 'true' || lower === 'false') { const truth = lower === 'true'; return judge((v) => typeof v === 'boolean' ? by(Number(v) - Number(truth)) : turned, { turned }) }
  const code = /^#[A-Z/0!?]+$/i.test(text) ? text.toUpperCase() : undefined
  if (code !== undefined) return judge((v) => (isFailure(v) && v.error === code) === !turned, { turned })
  if (numbers === undefined) {
    const like = hasWildcard(text) ? wildcard(text) : undefined
    const same: Fits = like === undefined ? (v) => typeof v === 'string' && sameWords(v, text) : (v) => typeof v === 'string' && like.test(v)
    return judge(turned ? (v) => !same(v) : same, { texts: like === undefined ? { words: text } : 'each', turned })
  }
  return judge((v) => typeof v === 'string' && by(compareText(v, text)), { texts: 'each' })
}
