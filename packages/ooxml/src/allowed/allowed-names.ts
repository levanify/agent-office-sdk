import { isElement, type Attributes, type Element, type Node } from '../xml/element.ts'
import { withoutHiddenSeries } from './hidden-series.ts'
import { knownNames, knownSpaces, wordLists } from './known-names.data.ts'

export type TextRule = 'left out' | 'as it stands' | RegExp | ((said: string) => string | undefined)
export interface NameDecisions {
  readonly copied: string
  readonly leftOut: string
  readonly texts: Readonly<Record<string, TextRule>>
}
interface AllowedElement {
  readonly kinds: ReadonlyMap<string, string>
  readonly rules: ReadonlyMap<string, TextRule>
}

const ownWords = '#',
  own: Readonly<Record<string, string>> = {
    'mc:AlternateContent': 'mc:AlternateContent',
    'mc:Choice': 'mc:Choice Requires=p',
    'mc:Fallback': 'mc:Fallback',
  }
const looks: Readonly<Record<string, RegExp>> = {
  n: /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[-+]?\d+)?(?:%|mm|cm|in|pt|pc|pi)?$/i,
  b: /^(?:[01tf]|true|false|on|off|)$/,
  h: /^(?:[0-9a-f]{0,16}|auto)$/i,
  g: /^\{?[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\}?$/i,
  d: /^\d{4}-\d\d-\d\d(?:T[\d:.]+)?(?:Z|[-+]\d\d:\d\d)?$/,
}
const prefixesAreKnown = (said: string): boolean => said.split(/\s+/).every((p) => p === '' || knownSpaces.has(p))
function fits(kind: string, value: string): boolean {
  if (kind === 'p') return prefixesAreKnown(value)
  const look = looks[kind]
  if (look !== undefined) return look.test(value)
  const words = wordLists[Number(kind)]
  return words !== undefined && value.split(/\s+/).every((w) => w !== '' && ` ${words} `.includes(` ${w} `))
}
const wordsIn = (text: string): readonly string[] => text.split(/\s+/).filter((w) => w !== '')
function kindsOf(name: string): ReadonlyMap<string, string> | undefined {
  const at = name.indexOf(':'),
    ending = `${name.slice(at + 1)} `,
    said =
      own[name] ??
      knownNames
        .get(name.slice(0, at))
        ?.split(';')
        .find((s) => `${s} `.startsWith(ending))
  return said === undefined
    ? undefined
    : new Map(
        said
          .split(' ')
          .slice(1)
          .map((s) => {
            const mark = s.lastIndexOf('=')
            return [s.slice(0, mark), s.slice(mark + 1)] as const
          }),
      )
}

const values: readonly string[] = ['w:val', 'm:val', 'val']
const losesItsValue = (before: Attributes, after: Attributes): boolean =>
  after !== before &&
  values.some((v) => before[v] !== undefined && after[v] === undefined) &&
  Object.keys(after).every((name) => name === 'k')

export class AllowedNames {
  readonly #lists: readonly NameDecisions[]
  readonly #copied: ReadonlySet<string>
  readonly #elements = new Map<string, AllowedElement | undefined>()
  constructor(lists: readonly NameDecisions[]) {
    this.#lists = lists
    this.#copied = new Set([...Object.keys(own), ...lists.flatMap((l) => wordsIn(l.copied))])
  }
  has(name: string): boolean {
    return this.#copied.has(name)
  }
  clean(whole: Element): Element | undefined {
    const e = whole.name === 'cx:chartSpace' ? withoutHiddenSeries(whole) : whole,
      allowed = this.#element(e.name)
    if (allowed === undefined) return undefined
    const attributes = this.#attributes(e.attributes, allowed)
    if (losesItsValue(e.attributes, attributes)) return undefined
    const children = e.children.flatMap((c): readonly Node[] => {
      const next = isElement(c) ? this.clean(c) : this.#said(allowed, ownWords, c)
      return next === undefined ? [] : [next]
    })
    return attributes === e.attributes &&
      children.length === e.children.length &&
      children.every((c, i) => c === e.children[i])
      ? e
      : { name: e.name, attributes, children }
  }
  undecided(prefixes: readonly string[]): readonly string[] {
    const leftOut = new Set(this.#lists.flatMap((l) => wordsIn(l.leftOut))),
      all = prefixes.flatMap((p) => (knownNames.get(p) ?? '').split(';').map((s) => `${p}:${s.split(' ')[0] ?? ''}`)),
      known = new Set(all)
    const both = [...leftOut].filter((n) => this.#copied.has(n)),
      strange = [...this.#copied, ...leftOut].filter(
        (n) => prefixes.includes(n.slice(0, n.indexOf(':'))) && !known.has(n),
      )
    const open = all.flatMap((name) => {
      if (leftOut.has(name)) return []
      if (!this.#copied.has(name)) return [name]
      const allowed = this.#element(name)
      return [...(allowed?.kinds ?? [])].flatMap(([key, kind]) =>
        kind === 't' && allowed?.rules.has(key) !== true ? [`${name}/${key}`] : [],
      )
    })
    return [
      ...open,
      ...both.map((n) => `${n} is copied and left out`),
      ...strange.map((n) => `${n} is not in the schema`),
    ]
  }
  #element(name: string): AllowedElement | undefined {
    if (this.#elements.has(name)) return this.#elements.get(name)
    const kinds = this.#copied.has(name) ? kindsOf(name) : undefined
    const rules = new Map(
        [...(kinds?.keys() ?? [])].flatMap((key) => {
          const rule = this.#decision(`${name}/${key}`) ?? this.#decision(key)
          return rule === undefined ? [] : [[key, rule] as const]
        }),
      ),
      made = kinds === undefined ? undefined : { kinds, rules }
    this.#elements.set(name, made)
    return made
  }
  #decision(key: string): TextRule | undefined {
    for (const { texts } of this.#lists) {
      const rule = Object.hasOwn(texts, key) ? texts[key] : undefined
      if (rule !== undefined) return rule
    }
    return undefined
  }
  #attributes(given: Attributes, allowed: AllowedElement): Attributes {
    const said = Object.entries(given),
      kept = said.flatMap(([key, value]) => {
        const next = this.#attribute(allowed, key, value)
        return next === undefined ? [] : [[key, next] as const]
      })
    return kept.length === said.length && kept.every(([, value], i) => value === said[i]?.[1])
      ? given
      : Object.fromEntries(kept)
  }
  #attribute(allowed: AllowedElement, key: string, value: string): string | undefined {
    if (key === 'k') return /^k_\w+$/.test(value) ? value : undefined
    if (key.startsWith('office:')) {
      const rule = this.#decision(key)
      return rule instanceof RegExp && rule.test(value) ? value : undefined
    }
    if (key === 'xml:space') return value === 'preserve' || value === 'default' ? value : undefined
    if (key.startsWith('xmlns:')) return knownSpaces.get(key.slice(6)) === value ? value : undefined
    return key === 'mc:Ignorable' ? wordsIn(value).filter(prefixesAreKnown).join(' ') : this.#said(allowed, key, value)
  }
  #said({ kinds, rules }: AllowedElement, key: string, value: string): string | undefined {
    const kind = kinds.get(key),
      rule = rules.get(key)
    if (rule !== undefined)
      return typeof rule === 'function'
        ? rule(value)
        : rule === 'as it stands' || (rule !== 'left out' && rule.test(value))
          ? value
          : undefined
    return kind !== undefined && kind !== 't' && kind.split('.').some((k) => fits(k, value)) ? value : undefined
  }
}
