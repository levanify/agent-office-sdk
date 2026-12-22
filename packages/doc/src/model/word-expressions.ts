import { fieldName, fieldWords } from './inline.ts'

export const instructions = [
  'DATE',
  'TIME',
  'REF',
  'NOTEREF',
  'SEQ',
  'IF',
  'PAGE',
  'NUMPAGES',
  'SECTIONPAGES',
  'PAGEREF',
  'TOC',
] as const
export const datePictures = ['yyyy-MM-dd', 'd MMMM yyyy', 'M/d/yyyy'] as const
const months = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
] as const
const knownPictures: ReadonlySet<string> = new Set([
  ...datePictures,
  'dd/MM/yyyy',
  'MM/dd/yyyy',
  'MMMM d, yyyy',
  'HH:mm',
  'HH:mm:ss',
])
export function clockPicture(code: string): string | undefined {
  const match =
    /^(DATE|TIME)(?:\s+\\@\s+(?:"([^"]{1,40})"|([^"\s]{1,40})))?(?:\s+\\\*\s+(?:MERGEFORMAT|CHARFORMAT))?$/i.exec(code)
  if (match === null) return undefined
  const picture = match[2] ?? match[3] ?? (fieldName(code) === 'TIME' ? 'HH:mm' : 'M/d/yyyy')
  return knownPictures.has(picture) ? picture : undefined
}
export function clockAnswer(code: string, now: string): string | undefined {
  const [year, month, day] = now.slice(0, 10).split('-'),
    picture = clockPicture(code)
  const name = months[Number(month) - 1]
  if (
    name === undefined ||
    day === undefined ||
    year === undefined ||
    !/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?Z?$/.test(now)
  )
    return undefined
  if (picture === undefined) return undefined
  switch (picture) {
    case 'yyyy-MM-dd':
      return now.slice(0, 10)
    case 'M/d/yyyy':
      return Number(month) + '/' + Number(day) + '/' + year
    case 'MM/dd/yyyy':
      return month + '/' + day + '/' + year
    case 'dd/MM/yyyy':
      return day + '/' + month + '/' + year
    case 'd MMMM yyyy':
      return Number(day) + ' ' + name + ' ' + year
    case 'MMMM d, yyyy':
      return name + ' ' + Number(day) + ', ' + year
    case 'HH:mm':
      return now.slice(11, 16)
    case 'HH:mm:ss':
      return now.slice(11, 19)
    default:
      return undefined
  }
}
const decimal = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/
export function conditionAnswer(code: string): string | undefined {
  const match =
    /^IF\s+("[^"\\]*"|[-+.\d]+)\s*(=|<>|>=|<=|>|<)\s*("[^"\\]*"|[-+.\d]+)\s+"([^"\\]*)"\s+"([^"\\]*)"(?:\s+\\\*\s+MERGEFORMAT)?$/i.exec(
      code,
    )
  if (match === null) return undefined
  const [, left = '', operator, right = '', yes, no] = match
  const value = (word: string) => (word.startsWith('"') ? word.slice(1, -1) : word)
  const a = value(left),
    b = value(right)
  if ((!left.startsWith('"') && !decimal.test(a)) || (!right.startsWith('"') && !decimal.test(b)) || /[?*]/.test(b))
    return undefined
  const numeric = decimal.test(a) && decimal.test(b)
  if (
    numeric &&
    (!Number.isFinite(Number(a)) ||
      !Number.isFinite(Number(b)) ||
      Math.abs(Number(a)) > Number.MAX_SAFE_INTEGER ||
      Math.abs(Number(b)) > Number.MAX_SAFE_INTEGER)
  )
    return undefined
  const order = numeric ? Number(a) - Number(b) : a.toLowerCase() === b.toLowerCase() ? 0 : undefined
  if (operator === '=') return order === 0 ? yes : no
  if (operator === '<>') return order !== 0 ? yes : no
  if (order === undefined) return undefined
  const passed =
    operator === '>' ? order > 0 : operator === '<' ? order < 0 : operator === '>=' ? order >= 0 : order <= 0
  return passed ? yes : no
}
export const plainPage = (code: string): boolean =>
  /^(?:PAGE|SECTIONPAGES|NUMPAGES)(?:\s+\\\*\s+(?:MERGEFORMAT|CHARFORMAT))?$/i.test(code)
export const plainPageReference = (code: string): boolean =>
  /^PAGEREF\s+\S+(?:\s+\\h)?(?:\s+\\\*\s+(?:MERGEFORMAT|CHARFORMAT))?$/i.test(code)
export function plainReference(code: string): boolean {
  const [name, target, ...args] = fieldWords(code)
  if (name === undefined || target === undefined || !/^[\p{L}_][\p{L}\p{N}_]*$/u.test(target)) return false
  if (fieldName(code) !== 'SEQ')
    return args.every((arg) => arg === '\\h' || (fieldName(code) === 'REF' && ['\\n', '\\w', '\\r'].includes(arg)))
  for (let i = 0; i < args.length; i++) {
    const arg = args[i]
    if (arg === '\\h' || arg === '\\n' || arg === '\\c') continue
    const value = args[++i] ?? ''
    if (arg === '\\r' && /^\d{1,9}$/.test(value)) continue
    if (arg === '\\s' && /^[1-9]$/.test(value)) continue
    if (
      arg === '\\*' &&
      ['ARABIC', 'Arabic', 'ROMAN', 'roman', 'ALPHABETIC', 'alphabetic', 'MERGEFORMAT'].includes(value)
    )
      continue
    return false
  }
  return true
}
