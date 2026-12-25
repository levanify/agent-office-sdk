import type { Fault } from './advice.ts'
import { isSame, labelOf, mapOf, own, type Kind, type Shape } from './shape.ts'

export type Say = (place: string, fault: Fault, why: string) => void
const holds = (s: Shape, kind: Kind): boolean => s.type === undefined || s.type.includes(kind)
const about = {
  minLength: 'string',
  maxLength: 'string',
  pattern: 'string',
  format: 'string',
  minItems: 'array',
  maxItems: 'array',
  uniqueItems: 'array',
} as const
const isAtLeast = (a: number | undefined, b: number): boolean => a !== undefined && a >= b
const isAtMost = (a: number | undefined, b: number): boolean => a !== undefined && a <= b

interface Edge {
  readonly at: number
  readonly leftOut: boolean
}
function edge(s: Shape, side: 'lowest' | 'highest'): Edge | undefined {
  const [at, beyond] = side === 'lowest' ? [s.minimum, s.exclusiveMinimum] : [s.maximum, s.exclusiveMaximum],
    sign = side === 'lowest' ? 1 : -1
  if (at === undefined) return beyond === undefined ? undefined : { at: beyond * sign, leftOut: true }
  return beyond === undefined || at * sign > beyond * sign
    ? { at: at * sign, leftOut: false }
    : { at: beyond * sign, leftOut: true }
}
const isInside = (wide: Edge | undefined, narrow: Edge | undefined): boolean =>
  wide === undefined ||
  (narrow !== undefined && (narrow.at > wide.at || (narrow.at === wide.at && (narrow.leftOut || !wide.leftOut))))

function wordsMatch({ pattern }: Shape, narrow: Shape): boolean {
  const said = narrow.const === undefined ? narrow.enum : [narrow.const]
  return (
    pattern !== undefined &&
    said !== undefined &&
    said.every((word) => typeof word === 'string' && new RegExp(pattern, 'u').test(word))
  )
}
function limits(wide: Shape, narrow: Shape, at: string, say: Say): void {
  for (const name of ['minLength', 'minItems'] as const) {
    const least = wide[name]
    if (least !== undefined && holds(narrow, about[name]) && !isAtLeast(narrow[name], least))
      say(at, 'stricter', `has another ${name}`)
  }
  for (const name of ['maxLength', 'maxItems'] as const) {
    const most = wide[name]
    if (most !== undefined && holds(narrow, about[name]) && !isAtMost(narrow[name], most))
      say(at, 'stricter', `has another ${name}`)
  }
  if (holds(narrow, 'number') || holds(narrow, 'integer'))
    for (const side of ['lowest', 'highest'] as const)
      if (!isInside(edge(wide, side), edge(narrow, side))) say(at, 'stricter', `has another ${side} number`)
  for (const name of ['pattern', 'format'] as const)
    if (
      wide[name] !== undefined &&
      holds(narrow, 'string') &&
      wide[name] !== narrow[name] &&
      !(name === 'pattern' && wordsMatch(wide, narrow))
    )
      say(at, 'stricter', `has another ${name}`)
  if (wide.multipleOf !== undefined && wide.multipleOf !== narrow.multipleOf) say(at, 'stricter', 'has another step')
  if (wide.uniqueItems === true && holds(narrow, 'array') && narrow.uniqueItems !== true)
    say(at, 'stricter', 'may not repeat anything on one side')
}
function words(wide: Shape, narrow: Shape, at: string, say: Say): void {
  const known = wide.const === undefined ? wide.enum : [wide.const]
  if (known === undefined) return
  const said = narrow.const === undefined ? narrow.enum : [narrow.const],
    extra = said?.filter((w) => !known.includes(w))
  if (extra === undefined) say(at, 'words', 'is limited to fixed words on one side only')
  else if (extra.length > 0) say(at, 'words', `"${extra.join('", "')}" is not known on the other side`)
}
function fields(wide: Shape, narrow: Shape, at: string, say: Say): void {
  const knows = wide.properties ?? {},
    gets = narrow.properties ?? {},
    isOpen = narrow.additionalProperties !== false,
    others = mapOf(wide),
    sent = mapOf(narrow)
  for (const name of wide.required ?? [])
    if (narrow.required?.includes(name) !== true)
      say(`${at}.${name}`, 'needed', 'is needed on one side and may be missing on the other')
  for (const [name, part] of Object.entries(gets)) {
    const there = own(knows, name)
    if (there !== undefined) mustAccept(there, part, `${at}.${name}`, say)
    else if (wide.additionalProperties === false) say(`${at}.${name}`, 'gone', 'is not accepted on the other side')
    else if (others !== undefined) mustAccept(others, part, `${at}.${name}`, say)
  }
  if (wide.additionalProperties === false && isOpen) say(at, 'closed', 'accepts only known fields on one side')
  if (others !== undefined && isOpen) mustAccept(others, sent ?? {}, `${at}.*`, say)
  if (wide.propertyNames !== undefined && isOpen)
    mustAccept(wide.propertyNames, narrow.propertyNames ?? {}, `${at}.name`, say)
  if (isOpen)
    for (const [name, part] of Object.entries(knows))
      if (own(gets, name) === undefined) {
        if (sent === undefined) say(`${at}.${name}`, 'meaning', 'gets a meaning that it did not have')
        else mustAccept(part, sent, `${at}.${name}`, say)
      }
}
export const accepts = (wide: Shape, narrow: Shape): boolean => {
  let fits = true
  mustAccept(wide, narrow, '', () => {
    fits = false
  })
  return fits
}

export function mustAccept(wide: Shape, narrow: Shape, at: string, say: Say): void {
  if (isSame(wide, narrow)) return
  if (wide.anyOf !== undefined || narrow.anyOf !== undefined) {
    const choices = wide.anyOf ?? [wide]
    for (const option of narrow.anyOf ?? [narrow]) {
      if (choices.some((c) => accepts(c, option))) continue
      const same = choices.filter((c) => labelOf(c) === labelOf(option)),
        [only] = same
      if (only !== undefined && same.length === 1 && choices.length > 1)
        mustAccept(only, option, `${at}${labelOf(option)}`, say)
      else say(`${at}${labelOf(option)}`, 'form', 'is a form that the other side does not accept')
    }
    return
  }
  const lost = (narrow.type ?? []).filter(
    (t) => wide.type !== undefined && !wide.type.includes(t) && !(t === 'integer' && wide.type.includes('number')),
  )
  if (wide.type !== undefined && (narrow.type === undefined || lost.length > 0))
    say(
      at,
      'kind',
      `can be ${narrow.type === undefined ? 'anything' : lost.join(' or ')} on one side, and only ${wide.type.join(' or ')} on the other`,
    )
  words(wide, narrow, at, say)
  limits(wide, narrow, at, say)
  if (wide.items !== undefined && holds(narrow, 'array')) mustAccept(wide.items, narrow.items ?? {}, `${at}[]`, say)
  if (!isSame(wide.prefixItems, narrow.prefixItems)) {
    if (wide.prefixItems?.length === narrow.prefixItems?.length)
      for (const [i, part] of (wide.prefixItems ?? []).entries())
        mustAccept(part, narrow.prefixItems?.[i] ?? {}, `${at}[${i}]`, say)
    else say(at, 'form', 'has another number of fixed items')
  }
  if (holds(narrow, 'object')) fields(wide, narrow, at, say)
}
