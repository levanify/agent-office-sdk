import { readAs, refuse, type Refusal, record } from '@office/core'
import { child, childrenOf, element, withAttributes, withChildren, type Element } from '@office/ooxml'
import { Result, Schema } from 'effect'
import type { DocReader } from './doc.ts'
import type { Making } from './making.ts'
import { lengthOf, setting, switchOf, twips, valueOf } from './tree.ts'

const name = 'AgentOfficeHyphenation'
function spelling(word: string): boolean {
  const letters = word.replaceAll('-', '').length
  return (
    letters >= 5 &&
    letters <= 64 &&
    !word.includes('--') &&
    (word.indexOf('-') === -1 || (word.indexOf('-') >= 2 && word.lastIndexOf('-') <= word.length - 4))
  )
}
const exceptions = Schema.Array(
  Schema.String.check(
    Schema.isMinLength(5),
    Schema.isMaxLength(96),
    Schema.isPattern(/^[a-zA-Z-]+$/),
    Schema.makeFilter(spelling),
  ),
).check(
  Schema.isMaxLength(128),
  Schema.makeFilter(
    (words) => new Set(words.map((word) => word.replaceAll('-', '').toLowerCase())).size === words.length,
  ),
)
export const Hyphenation = record({
  language: Schema.Literal('en-US'),
  zone: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1584)),
  exceptions,
})
type Policy = typeof Hyphenation.Type
function variable(settings: Element | undefined) {
  return childrenOf(child(settings, 'w:docVars'), 'w:docVar').filter(
    (entry) => entry.attributes['w:name']?.toLowerCase() === name.toLowerCase(),
  )
}
function overrides(entry: Element | undefined) {
  const raw = entry?.attributes['w:val']
  if (raw === undefined || raw.length > 12500 || !raw.startsWith('en-US:')) return undefined
  const words = readAs(exceptions, raw.length === 6 ? [] : raw.slice(6).split(','))
  return Result.isSuccess(words) ? words.success : undefined
}
export function wordPolicy(settings: Element | undefined): Policy | undefined {
  if (switchOf(settings, 'w:autoHyphenation') !== true) return undefined
  const entries = variable(settings)
  const zone = lengthOf(valueOf(settings, 'w:hyphenationZone'))
  return {
    language: 'en-US',
    zone: zone === undefined || zone < 0 || zone > 1584 ? 0 : zone,
    exceptions: entries.length === 1 ? (overrides(entries[0]) ?? []) : [],
  }
}
export function planHyphenation(doc: DocReader, making: Making, next: Policy | null): Refusal<'invalid'> | undefined {
  const settings = doc.tree(doc.related('settings') ?? '')
  const entries = variable(settings)
  const before = entries[0]
  if (entries.length > 1 || (before !== undefined && overrides(before) === undefined))
    return refuse('invalid', 'The document already uses the hyphenation variable for other data')
  const current = wordPolicy(settings)
  if (next === null) {
    if (current !== undefined) making.slot('settings', setting('w:autoHyphenation', false))
    return undefined
  }
  const amount = twips(next.zone)
  if (current === undefined) making.slot('settings', setting('w:autoHyphenation', true))
  if (current === undefined || twips(current.zone) !== amount)
    making.slot('settings', setting('w:hyphenationZone', amount))
  const value = 'en-US:' + next.exceptions.join(',')
  if (before?.attributes['w:val'] !== value) {
    const vars = child(settings, 'w:docVars') ?? element('w:docVars')
    const updated = withAttributes(before ?? element('w:docVar', { 'w:name': name }), { 'w:val': value })
    making.slot(
      'settings',
      withChildren(
        vars,
        before === undefined
          ? [...vars.children, updated]
          : vars.children.map((item) => (item === before ? updated : item)),
      ),
    )
  }
  return undefined
}
