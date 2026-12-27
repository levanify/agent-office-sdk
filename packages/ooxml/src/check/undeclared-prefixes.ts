import { elementsOf, type Element } from '../xml/element.ts'
import { isDeclaration, nameOf, namesIn, outside, scopeIn, type Scope } from '../xml/meaning.ts'
import { found, type Found } from './fault.ts'

function prefixesUsed(e: Element, scope: Scope): readonly string[] {
  const { prefix, local } = nameOf(e.name),
    holder = `${scope.get(prefix) ?? ''} ${local}`
  return [
    prefix,
    ...Object.entries(e.attributes).flatMap(([name, value]) => {
      if (isDeclaration(name)) return []
      const own = nameOf(name)
      return namesIn(holder, scope.get(own.prefix) ?? '', own.local) === 'prefixes'
        ? [own.prefix, ...value.split(/\s+/)]
        : [own.prefix]
    }),
  ]
}
export function checkPrefixes(root: Element): readonly Found[] {
  const missing = new Map<string, string>(),
    left: (readonly [Element, Scope])[] = [[root, outside]]
  for (let next = left.pop(); next !== undefined; next = left.pop()) {
    const [e, outer] = next,
      scope = scopeIn(e, outer)
    for (const prefix of prefixesUsed(e, scope))
      if (prefix !== '' && prefix !== 'xml' && !scope.has(prefix) && !missing.has(prefix)) missing.set(prefix, e.name)
    for (const child of elementsOf(e)) left.push([child, scope])
  }
  return [...missing].map(([prefix, place]) =>
    found('broken xml', place, `The prefix ${prefix} is used here but declared nowhere around it`),
  )
}
