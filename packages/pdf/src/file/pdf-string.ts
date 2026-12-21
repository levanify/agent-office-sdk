import type { Value } from './objects.ts'

export function decode(value: Value | undefined): string | undefined {
  if (typeof value !== 'string') return undefined
  if (value.startsWith('(')) return value.slice(1, -1).replaceAll(/\\([()\\])/g, '$1')
  if (!/^<FEFF(?:[A-F0-9]{4})+>$/i.test(value)) return undefined
  let title = ''
  for (let i = 5; i < value.length - 1; i += 4) title += String.fromCharCode(Number.parseInt(value.slice(i, i + 4), 16))
  return title
}

export function encode(title: string): string {
  let hex = 'FEFF'
  for (let i = 0; i < title.length; i++) hex += title.charCodeAt(i).toString(16).padStart(4, '0')
  return '<' + hex.toUpperCase() + '>'
}
