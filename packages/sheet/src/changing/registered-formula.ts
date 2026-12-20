import { refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { tokensIn, Unreadable } from '../calculator/formula-tokens.ts'
import { treeFrom, type Tree } from '../calculator/formula-tree.ts'
import { whyBadName } from './name-rules.ts'

const identifier = z.string().regex(/^[A-Za-z][A-Za-z0-9]{0,23}$/)
const scalar = z.enum(['number', 'text', 'boolean'])
export const signatureOf = z.strictObject({
  package: identifier, version: z.int().min(1).max(999999),
  parameters: z.array(z.strictObject({ name: identifier, type: scalar })).min(1).max(8),
  returns: scalar,
}).describe('Register AO_Package_Function_v1 with 1 to 8 typed scalar parameters. The formula can refer only to those parameters. Use a new version to change it.')
export type Signature = z.output<typeof signatureOf>
const guard = { number: 'ISNUMBER', text: 'ISTEXT', boolean: 'ISLOGICAL' } as const
const operations: readonly string[] = ['ABS', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'MIN', 'MAX', 'SUM', 'IF', 'AND', 'OR', 'NOT', 'LEN', 'LOWER', 'UPPER', 'TRIM']
function approved(tree: Tree, names: readonly string[]): boolean {
  switch (tree.kind) {
    case 'name': return tree.sheet === undefined && names.includes(tree.name.toLowerCase())
    case 'value': return tree.value !== null && typeof tree.value !== 'object'
    case 'group': case 'minus': case 'plus': case 'percent': return approved(tree.of, names)
    case 'operation': return approved(tree.first, names) && tree.rest.every(({ by, right }) => by !== '&' && approved(right, names))
    case 'call': return operations.includes(tree.name) && tree.inputs.every((t) => approved(t, names))
    case 'apply': case 'array': case 'intersection': case 'omitted': case 'range': case 'reference':
    case 'single': case 'spilled': case 'spot': case 'table': case 'union': return false
  }
}
export function registeredFormula(name: string, expression: string, signature: Signature): string | Refusal<'bad_name' | 'invalid' | 'unsupported'> {
  const { parameters, returns, version } = signature
  const parts = name.split('_')
  if (parts.length !== 4 || parts[0] !== 'AO' || parts[1] !== signature.package || !identifier.safeParse(parts[2]).success || parts[3] !== 'v' + version) return refuse('bad_name', 'Use AO_' + signature.package + '_Function_v' + version + ' with your function name')
  const names = parameters.map((p) => p.name.toLowerCase())
  if (new Set(names).size !== names.length || names.some((word) => word === 'aoresult' || whyBadName(word) !== undefined)) return refuse('bad_name', 'Use different parameter names that are not cell addresses or aoResult')
  const body = expression.slice(1)
  if (!expression.startsWith('=') || body.length > 512) return refuse('invalid', 'Begin with = and use at most 512 characters in the expression')
  try {
    const tokens = tokensIn(body)
    if (tokens.length > 128 || !approved(treeFrom(tokens), names)) return refuse('unsupported', 'Use only the parameters, arithmetic, comparisons and these functions in at most 128 tokens. ' + operations.join(', '))
  } catch (e) {
    if (e instanceof Unreadable) return refuse('invalid', 'Check the expression and its parentheses')
    throw e
  }
  const tests = parameters.map((p) => guard[p.type] + '(' + p.name + ')').join(',')
  return '=LAMBDA(' + names.join(',') + ',IF(AND(' + tests + '),LET(aoResult,' + body + ',IF(' + guard[returns] + '(aoResult),aoResult,IF(ISERROR(aoResult),aoResult,#VALUE!))),#VALUE!))'
}
