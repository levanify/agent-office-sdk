import { functionNamed, functionNames } from '../calculator/function-list.ts'

const argument = (take: string): string => {
  if (take.endsWith('?')) return '[' + take.replace(/\?+$/, '') + ']'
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
