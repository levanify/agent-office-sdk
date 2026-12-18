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

export function criterion(wanted: Scalar, date1904 = false): Fits {
  if (isFailure(wanted)) return (v) => isFailure(v) && v.error === wanted.error
  if (typeof wanted === 'boolean') return (v) => v === wanted
  if (typeof wanted !== 'string') { const n = wanted ?? 0; return (v) => typeof v === 'number' ? leftover(v, n, v - n) === 0 : typeof v === 'string' && numberIn(v, { date1904 }) === n }
  const said = orderIn(wanted), order = said ?? '=', text = said === undefined ? wanted : wanted.slice(said.length), by = orders[order]
  const n = text.trim() === '' ? undefined : numberIn(text, { date1904 })
  if (n !== undefined) return (v) => typeof v === 'number' ? by(v - n) : order === '<>' ? !(typeof v === 'string' && numberIn(v, { date1904 }) === n) : order === '=' && typeof v === 'string' && numberIn(v, { date1904 }) === n
  if (text === '') return order === '=' ? said === undefined ? (v) => v === null || v === '' : (v) => v === null : order === '<>' ? (v) => v !== null : () => false
  const lower = text.toLowerCase()
  if (lower === 'true' || lower === 'false') { const truth = lower === 'true'; return (v) => typeof v === 'boolean' ? by(Number(v) - Number(truth)) : order === '<>' }
  const code = /^#[A-Z/0!?]+$/i.test(text) ? text.toUpperCase() : undefined
  if (code !== undefined) return (v) => (isFailure(v) && v.error === code) === (order !== '<>')
  if (order === '=' || order === '<>') {
    const like = hasWildcard(text) ? wildcard(text) : undefined
    const fits: Fits = like === undefined ? (v) => typeof v === 'string' && sameWords(v, text) : (v) => typeof v === 'string' && like.test(v)
    return order === '=' ? fits : (v) => !fits(v)
  }
  return (v) => typeof v === 'string' && by(compareText(v, text))
}
