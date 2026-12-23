import { mayOpen } from '@office/draw'
import type { DocReader } from './doc.ts'
import { fieldWords, type Piece } from './inline.ts'

export const innerGoal = '#'
const inner = (name: string | undefined): string | undefined =>
  name === undefined || name === '' ? undefined : `${innerGoal}${name}`
const outer = (address: string | undefined): string | undefined =>
  address !== undefined && mayOpen(address) ? address : undefined
const references: ReadonlySet<string> = new Set(['REF', 'PAGEREF', 'NOTEREF'])
const taking: ReadonlySet<string> = new Set(['\\l', '\\o', '\\t'])

function fieldGoal(code: string): string | undefined {
  const [name = '', ...words] = fieldWords(code),
    kind = name.toUpperCase()
  if (references.has(kind)) return words.some((word) => word.toLowerCase() === '\\h') ? inner(words[0]) : undefined
  if (kind !== 'HYPERLINK') return undefined
  let address: string | undefined, bookmark: string | undefined
  for (let i = 0; i < words.length; i++) {
    const word = words[i] ?? '',
      option = word.toLowerCase()
    if (option === '\\l') bookmark = words[i + 1]
    if (taking.has(option)) i++
    else if (!word.startsWith('\\')) address ??= word
  }
  return address === undefined ? inner(bookmark) : outer(address)
}
export function linkGoal(doc: DocReader, path: string, { link, field }: Piece): string | undefined {
  if (link === undefined) return field === undefined ? undefined : fieldGoal(field.code)
  const relation = doc.relation(path, link.attributes['r:id'])
  return relation?.external === true ? outer(relation.target) : inner(link.attributes['w:anchor'])
}
