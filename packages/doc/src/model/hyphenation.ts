import { refuse, type Refusal } from '@office/core'
import { child, childrenOf, element, withAttributes, withChildren, type Element } from '@office/ooxml'
import { z } from 'zod'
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
const exceptions = z
  .array(
    z
      .string()
      .min(5)
      .max(96)
      .regex(/^[a-zA-Z-]+$/)
      .refine(spelling),
  )
  .max(128)
  .refine((words) => new Set(words.map((word) => word.replaceAll('-', '').toLowerCase())).size === words.length)
export const Hyphenation = z
  .strictObject({ language: z.literal('en-US'), zone: z.number().min(0).max(1584), exceptions })
  .readonly()
type Policy = z.infer<typeof Hyphenation>
function variable(settings: Element | undefined) {
  return childrenOf(child(settings, 'w:docVars'), 'w:docVar').filter(
    (entry) => entry.attributes['w:name']?.toLowerCase() === name.toLowerCase(),
  )
}
function overrides(entry: Element | undefined) {
  const raw = entry?.attributes['w:val']
  if (raw === undefined || raw.length > 12500 || !raw.startsWith('en-US:')) return undefined
  const words = exceptions.safeParse(raw.length === 6 ? [] : raw.slice(6).split(','))
  return words.success ? words.data : undefined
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
