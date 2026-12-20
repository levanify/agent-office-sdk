import { functionNamed, functionNames } from '../calculator/function-list.ts'

type Argument = NonNullable<ReturnType<typeof functionNamed>>['takes'][number]
const argument = (take: Argument): string => {
  if (take.endsWith('?')) return '[' + take.slice(0, take.endsWith('??') ? -2 : -1) + ']'
  return take.endsWith('*') ? take.slice(0, -1) + '...' : take
}

export function formulaCatalog() {
  return functionNames().toSorted().map((name) => {
    if (name === 'LET') return { name, syntax: 'LET(name, value, [name, value]..., calculation)', kind: 'binding' } as const
    if (name === 'LAMBDA') return { name, syntax: 'LAMBDA([parameter]..., calculation)', kind: 'binding' } as const
    const fn = functionNamed(name)
    if (fn === undefined) throw new Error('No registered formula for ' + name)
    const inputs = fn.takes.map(argument)
    if (fn.again.length > 0) inputs.push('(' + fn.again.map(argument).join(', ') + ')...')
    return {
      name, kind: 'function', syntax: name + '(' + inputs.join(', ') + ')',
      minimum: fn.least, maximum: fn.most, returns: fn.gives, errors: fn.errors,
    } as const
  })
}
