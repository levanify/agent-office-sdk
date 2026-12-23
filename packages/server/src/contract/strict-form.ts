import { z } from 'zod'

const Forms = z.object({ by: z.string(), forms: z.record(z.string(), z.array(z.string())) })
const Fields = z.record(z.string(), z.unknown())
const Described = z.object({
  type: z.union([z.string(), z.array(z.string())]).optional(),
  anyOf: z.array(z.unknown()).optional(),
  oneOf: z.array(z.unknown()).optional(),
  items: z.unknown().optional(),
  properties: Fields.optional(),
  required: z.array(z.string()).optional(),
  'x-known': z.array(z.string()).optional(),
  'x-forms': Forms.optional(),
})
const typeOf = (value: unknown): string =>
  value === null
    ? 'null'
    : Array.isArray(value)
      ? 'array'
      : typeof value === 'number' && Number.isInteger(value)
        ? 'integer'
        : typeof value
const names = (list: readonly string[]): readonly (readonly string[])[] =>
  list.map((f) => f.replace('?', '').split(/[|/]/))

export function problemsIn(schema: unknown, value: unknown, at: string): readonly string[] {
  const {
    type,
    oneOf,
    anyOf = oneOf,
    items,
    properties,
    required,
    'x-known': known,
    'x-forms': forms,
  } = Described.parse(schema)
  if (anyOf !== undefined)
    return anyOf.some((s) => problemsIn(s, value, at).length === 0) ? [] : [`${at} has none of its forms`]
  const its = typeOf(value),
    types = type === undefined ? undefined : [type].flat()
  if (types !== undefined && !types.includes(its) && !(its === 'integer' && types.includes('number')))
    return [`${at} is ${its}, not ${types.join(' or ')}`]
  if (known !== undefined && typeof value === 'string' && !known.includes(value)) return [`${at} says "${value}"`]
  if (Array.isArray(value))
    return items === undefined ? [] : value.flatMap((v, i) => problemsIn(items, v, `${at}[${i}]`))
  if (its !== 'object' || properties === undefined) return []
  const fields = Fields.parse(value),
    has = (name: string): boolean => fields[name] !== undefined
  const out = [
    ...(required ?? []).filter((r) => !has(r)).map((r) => `${at}.${r} is missing`),
    ...Object.entries(fields).flatMap(([name, v]) =>
      v === undefined
        ? []
        : Object.hasOwn(properties, name)
          ? problemsIn(properties[name], v, `${at}.${name}`)
          : [`${at}.${name} is not in the contract`],
    ),
  ]
  const word = forms === undefined ? undefined : String(fields[forms.by]),
    form = word === undefined ? undefined : forms?.forms[word]
  if (forms === undefined) return out
  if (form === undefined) return [...out, `${at} has no form for ${String(word)}`]
  const mine = new Set(names(form).flat()),
    others = new Set(
      Object.values(forms.forms)
        .flatMap((f) => names(f).flat())
        .filter((f) => !mine.has(f)),
    )
  return [
    ...out,
    ...form
      .filter((f) => !f.endsWith('?') && !f.split(/[|/]/).some(has))
      .map((f) => `${at} is ${String(word)} without ${f}`),
    ...form
      .filter((f) => f.includes('/') && f.replace('?', '').split('/').filter(has).length > 1)
      .map((f) => `${at} has more than one of ${f}`),
    ...[...others].filter(has).map((f) => `${at} is ${String(word)} and still has ${f}`),
  ]
}
