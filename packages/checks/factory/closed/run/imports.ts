import { parseSync } from 'rolldown/utils'

interface Said {
  readonly entries: readonly { readonly isType: boolean }[]
}
interface Imports {
  readonly named: readonly string[]
  readonly all: readonly string[]
}
const runs = ({ entries }: Said): boolean => entries.length === 0 || entries.some((entry) => !entry.isType)
export function importsIn(file: string, source: string): Imports {
  const { module, errors } = parseSync(file, source)
  if (errors.length > 0) throw new Error(`Cannot read the imports of ${file}: ${errors[0]?.message ?? ''}`)
  const named = module.staticImports.filter(runs).map(({ moduleRequest }) => moduleRequest.value)
  const passedOn = module.staticExports
    .filter(runs)
    .flatMap(({ entries }) => entries.flatMap(({ moduleRequest }) => moduleRequest?.value ?? []))
  const later = module.dynamicImports
    .map(({ moduleRequest }) => source.slice(moduleRequest.start, moduleRequest.end))
    .flatMap((text) => /^(['"`])([^$]*)\1$/.exec(text)?.[2] ?? [])
  return { named, all: [...new Set([...named, ...passedOn, ...later])] }
}
