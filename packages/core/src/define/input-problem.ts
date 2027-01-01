import { look, type Issue, type Path } from './issues.ts'
import type { Unread } from './read-as.ts'

const mostSaid = 4
const depth = (issues: readonly Issue[]): number => issues.reduce((most, i) => Math.max(most, i.path.length), 0)
const wasMissing = (issues: readonly Issue[]): boolean =>
  issues.some((i) => (i.kind === 'type' ? i.missing : i.kind === 'none' && i.branches.some(wasMissing)))
function inside(issue: Issue, above: Path): readonly string[] {
  const path = [...above, ...issue.path],
    at = path
      .map((p) => (typeof p === 'number' ? `[${p}]` : `.${String(p)}`))
      .join('')
      .replace(/^\./, ''),
    name = at === '' ? 'The input' : at
  switch (issue.kind) {
    case 'unknown':
      return issue.keys.map((key) => `"${key}" is not known${at === '' ? '' : ` in ${at}`}`)
    case 'says':
      return [`${name}: ${issue.text}`]
    case 'type':
      return [issue.missing ? `${name} is missing` : `${name} has to be ${issue.wanted}`]
    case 'none': {
      const branches = issue.branches
          .filter((b) => b.length > 0)
          .toSorted((a, b) => (depth(a) === depth(b) ? a.length - b.length : depth(b) - depth(a))),
        [closest = []] = branches
      if (depth(closest) > 0) return closest.flatMap((i) => inside(i, path))
      const wanted = [...new Set(branches.flatMap((b) => b.flatMap((i) => (i.kind === 'type' ? [i.wanted] : []))))]
      if (issue.missing && branches.some(wasMissing)) return [`${name} is missing`]
      return [wanted.length === 0 ? `${name} is not right` : `${name} has to be ${wanted.join(' or ')}`]
    }
  }
}
const kindOf = (value: unknown): string => {
  if (typeof value === 'number') return Number.isFinite(value) ? 'number' : String(value)
  if (typeof value !== 'object') return typeof value
  const kind = Object.prototype.toString.call(value).slice(8, -1)
  return ['Null', 'Array', 'Object'].includes(kind) ? kind.toLowerCase() : kind
}
const valueAt = (given: unknown, path: Path): unknown =>
  path.reduce<unknown>(
    (at, key) => (typeof at === 'object' && at !== null ? Object.getOwnPropertyDescriptor(at, key)?.value : undefined),
    given,
  )
export interface Problem {
  readonly path: Path
  readonly message: string
  readonly unknown?: readonly string[]
}
export const issuesIn = ({ schema, given }: Unread): readonly Problem[] =>
  look(schema.ast)(given, []).map((issue) => {
    const { path } = issue
    switch (issue.kind) {
      case 'says':
        return { path, message: issue.text }
      case 'type':
        return { path, message: `Invalid input: expected ${issue.wanted}, received ${kindOf(valueAt(given, path))}` }
      case 'unknown':
        return {
          path,
          message: `Unrecognized key${issue.keys.length > 1 ? 's' : ''}: ${issue.keys.map((key) => `"${key}"`).join(', ')}`,
          unknown: issue.keys,
        }
      case 'none':
        return {
          path,
          message:
            issue.names === undefined
              ? 'Invalid input'
              : `Invalid discriminator value. Expected ${issue.names.map((name) => `'${String(name)}'`).join(' | ')}`,
        }
    }
  })
export function problemWith({ schema, given }: Unread): string {
  const all = [...new Set(look(schema.ast)(given, []).flatMap((i) => inside(i, [])))]
  return `${all.slice(0, mostSaid).join('. ')}${all.length > mostSaid ? `, and ${all.length - mostSaid} more problems` : ''}`
}
