import { chartAttributeValues } from './chart-attributes.data.ts'
import { elementsOf, type Element } from '../xml/element.ts'
import { found, type Found } from './fault.ts'
import { shapeOf, type Shape } from './shape-table.ts'
import { roots } from './shapes.data.ts'

const prefixOf = (name: string): string => {
  const mark = name.indexOf(':')
  return mark < 0 ? '' : name.slice(0, mark)
}
const strictPrefixes: ReadonlySet<string> = new Set(['s', 'xdr', 'c', 'a', 'p', 'w', 'pic', 'r'])
const lenient: ReadonlySet<string> = new Set(['c:showDLblsOverMax'])

export class OrderCheck {
  readonly #shapes = new Map<string, Shape | undefined>()
  readonly #main: string
  readonly #found: Found[] = []
  constructor(main: string) {
    this.#main = main
  }
  static of(tree: Element, main: string): readonly Found[] {
    const check = new OrderCheck(main),
      type = roots.get(check.#full(tree.name))
    if (type !== undefined) check.#walk(tree, type, tree.name)
    return check.#found
  }
  #full(name: string): string {
    return name.includes(':') || this.#main === '' ? name : `${this.#main}:${name}`
  }
  #shape(type: string): Shape | undefined {
    if (!this.#shapes.has(type)) this.#shapes.set(type, shapeOf(type))
    return this.#shapes.get(type)
  }
  #walk(e: Element, type: string, place: string): void {
    const shape = this.#shape(type)
    if (shape === undefined || shape.open) return
    const add = (kind: Found['kind'], message: string): void => {
        this.#found.push(found(kind, place, message))
      },
      seen = new Map<string, number>()
    if (type.startsWith('c:'))
      for (const [attribute, raw] of Object.entries(e.attributes)) {
        const choices = chartAttributeValues.get(type + '/' + attribute)
        if (choices !== undefined && !choices.split(' ').includes(choices === 'true false 1 0' ? raw.trim() : raw))
          add('chart', e.name + ' @' + attribute + ' rejects "' + raw + '". Expected one of ' + choices)
      }
    let rank = 0
    for (const name of Object.keys(e.attributes))
      if (known(name) && !shape.attributes.has(name) && !shape.attributes.has('*'))
        add('unknown attribute', `${e.name} cannot have ${name}`)
    for (const name of shape.needed)
      if (e.attributes[name] === undefined && e.attributes[`${prefixOf(this.#full(e.name))}:${name}`] === undefined)
        add('missing attribute', `${e.name} needs ${name}`)
    for (const c of elementsOf(e)) {
      const name = this.#full(c.name),
        rules = shape.children.get(name)
      if (name === 'mc:AlternateContent') continue
      if (rules === undefined) {
        if (strictPrefixes.has(prefixOf(name))) add('unknown element', `${c.name} cannot stand in ${e.name}`)
        continue
      }
      const rule = rules.find((r) => r.rank >= rank) ?? rules[0]
      if (rule === undefined) continue
      if (rule.rank < rank) {
        if (!lenient.has(name)) add('wrong order', `${c.name} stands too late in ${e.name}`)
      } else if (name !== 'c:extLst') ({ rank } = rule)
      const count = (seen.get(name) ?? 0) + 1
      seen.set(name, count)
      if (count > 1 && !rules.some((r) => r.many) && rules.length === 1)
        add('too many', `${e.name} has more than one ${c.name}`)
      if (rule.type !== undefined) this.#walk(c, rule.type, `${place}/${c.name}`)
    }
    for (const rule of shape.required)
      if (!seen.has(rule.name) && !elementsOf(e).some((c) => c.name === 'mc:AlternateContent'))
        add('missing element', `${e.name} needs ${rule.name}`)
  }
}
const known = (name: string): boolean => name !== 'xmlns' && (!name.includes(':') || name.startsWith('r:'))
