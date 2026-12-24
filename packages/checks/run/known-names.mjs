import { readdirSync, readFileSync, writeFileSync } from 'node:fs'
import { prefixes } from '../../ooxml/src/xml/prefixes.data.ts'

const folder = 'reference/open-xml-sdk/data/'
const read = (path) => JSON.parse(readFileSync(`${folder}${path}`, 'utf8').replace(/^\uFEFF/, ''))
const wanted = new Set([
  'a',
  'pic',
  'c',
  'cdr',
  'dgm',
  'dsp',
  'a14',
  'a15',
  'a16',
  'asvg',
  'c14',
  'c15',
  'c16',
  'c16r3',
  'cx',
  'cs',
  'adec',
  'a1611',
  'ahyp',
  'thm15',
  'w',
  'm',
  'wp',
  'wp14',
  'wps',
  'wpg',
  'wpc',
  'w14',
  'w15',
  'w16cex',
  'w16cid',
  'w16cur',
  'w16du',
  'w16se',
  'v',
  'o',
  'w10',
  'p',
  'p14',
  'p15',
])
const ours = new Map(read('namespaces.json').map(({ Prefix, Uri }) => [Prefix, prefixes.get(Uri) || Prefix])),
  codes = new Map(read('typed/namespaces.json').map(({ Prefix, Namespace }) => [Namespace, Prefix]))
const named = (name) => {
  const at = name.indexOf(':'),
    prefix = name.slice(0, at)
  return prefix === '' ? name.slice(at + 1) : `${ours.get(prefix) ?? prefix}:${name.slice(at + 1)}`
}
const types = new Map(),
  classes = new Map(),
  words = new Map()
for (const file of readdirSync(`${folder}schemas`).sort()) {
  const { Types = [], Enums = [] } = read(`schemas/${file}`)
  for (const t of Types) {
    types.set(t.Name, { ...t, file })
    classes.set(`${file} ${t.ClassName}`, { ...t, file })
  }
  for (const e of Enums)
    words.set(
      `${e.Type.slice(0, e.Type.indexOf(':'))} ${e.Name}`,
      e.Facets.map((f) => f.Value),
    )
}
const attributesOf = (t) => {
  const base = classes.get(`${t.file} ${t.BaseClass}`)
  return [...(t.Attributes ?? []), ...(base === undefined ? [] : attributesOf(base))]
}
const lists = new Map(),
  numbered = new Map()
const listOf = (values) => {
  const key = [...new Set(values)].sort().join(' ')
  if (!lists.has(key)) lists.set(key, lists.size)
  return String(lists.get(key))
}
const patterns = [
  [/mm\|cm\|in/, 'n'],
  [/%/, 'n'],
  [/\[0-9A-F\]\{8\}/, 'g'],
  [/0-9a-fA-F/, 'h'],
  [/^\[01\]/, 'n'],
  [/auto/, 'h'],
]
function kindOf(type, validators = []) {
  const choice = /EnumValue<(.+)\.(\w+)>/.exec(type)
  if (choice !== null) {
    const found = words.get(`${codes.get(choice[1])} ${choice[2]}`)
    if (found === undefined) throw new Error(`No list for ${type}`)
    return found.some((w) => /\s/.test(w))
      ? 't'
      : [...found].sort().join(' ') === 'off on'
        ? 'b'
        : listOf(
            codes.get(choice[1]) === 'w' && found.includes('left') && found.includes('right')
              ? [...found, 'start', 'end']
              : found,
          )
  }
  if (/Boolean|TrueFalse|OnOff/.test(type)) return 'b'
  if (/Int|Decimal|Double|Single|Byte/.test(type)) return 'n'
  if (type.startsWith('HexBinary')) return 'h'
  if (type.startsWith('DateTime')) return 'd'
  const said = validators
    .flatMap((v) => v.Arguments ?? [])
    .filter((a) => a.Name === 'Pattern')
    .map((a) => a.Value)
  for (const [look, kind] of patterns)
    if (said.length > 0 && said.every((s) => look.test(s)))
      return kind === 'g' && validators.some((v) => v.Name === 'NumberValidator' && v.UnionId !== undefined)
        ? 'g.n'
        : kind
  return 't'
}
const known = new Map()
for (const t of types.values()) {
  const name = t.Name.slice(t.Name.indexOf('/') + 1)
  if (name === '' || t.Name.endsWith('/')) continue
  const full = named(name)
  if (!wanted.has(full.slice(0, Math.max(0, full.indexOf(':'))))) continue
  const kinds = known.get(full) ?? new Map()
  known.set(full, kinds)
  const add = (key, kind) => {
    kinds.set(key, new Set([...(kinds.get(key) ?? []), ...kind.split('.')]))
  }
  for (const a of attributesOf(t)) add(named(a.QName), kindOf(a.Type, a.Validators))
  if (t.IsLeafText) add('#', 't')
}
for (const [key, at] of lists) numbered.set(at, key)
const byPrefix = new Map()
for (const [name, kinds] of [...known].sort(([a], [b]) => (a < b ? -1 : 1))) {
  const [prefix, own] = name.split(':'),
    said = [...kinds].map(([key, kind]) => `${key}=${kind.has('t') ? 't' : [...kind].sort().join('.')}`)
  byPrefix.set(prefix, [...(byPrefix.get(prefix) ?? []), [own, ...said].join(' ')])
}
const required = [
  ['cx1', 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex'],
  ['cx2', 'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex'],
]
const spaces = read('namespaces.json')
  .map(({ Prefix, Uri }) => [prefixes.get(Uri) || Prefix, Uri])
  .filter(([prefix]) => wanted.has(prefix) || prefix === 'r' || prefix === 'mc')
  .concat(required)
  .sort(([a], [b]) => (a < b ? -1 : 1))
writeFileSync(
  'packages/ooxml/src/allowed/known-names.data.ts',
  `export const knownSpaces: ReadonlyMap<string, string> = new Map([\n${spaces.map(([prefix, uri]) => `  ['${prefix}', '${uri}'],`).join('\n')}\n])\nexport const wordLists: readonly string[] = [\n${[
    ...numbered,
  ]
    .sort(([a], [b]) => a - b)
    .map(([, key]) => `  '${key}',`)
    .join(
      '\n',
    )}\n]\nexport const knownNames: ReadonlyMap<string, string> = new Map([\n${[...byPrefix].map(([prefix, all]) => `  ['${prefix}', '${all.join(';')}'],`).join('\n')}\n])\n`,
)
console.log(`${known.size} elements, ${numbered.size} lists`)
