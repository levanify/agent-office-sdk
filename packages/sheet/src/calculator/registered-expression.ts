import { readAs, workbookRegistration, refuse, type Refusal } from '@office/core'
import { Result } from 'effect'
import { tokensIn, Unreadable } from './formula-tokens.ts'
import { treeFrom, type Tree } from './formula-tree.ts'
import { whyBadName } from '../model/defined-name.ts'
const { signatureOf, limits, operations } = workbookRegistration
type Signature = typeof signatureOf.Type
const guard = { number: 'ISNUMBER', text: 'ISTEXT', boolean: 'ISLOGICAL' } as const
function approved(tree: Tree, names: readonly string[]): boolean {
  switch (tree.kind) {
    case 'name':
      return tree.sheet === undefined && names.includes(tree.name.toLowerCase())
    case 'value':
      return tree.value !== null && typeof tree.value !== 'object'
    case 'group':
    case 'minus':
    case 'plus':
    case 'percent':
      return approved(tree.of, names)
    case 'operation':
      return approved(tree.first, names) && tree.rest.every(({ by, right }) => by !== '&' && approved(right, names))
    case 'call':
      return Result.isSuccess(readAs(operations, tree.name)) && tree.inputs.every((t) => approved(t, names))
    case 'apply':
    case 'array':
    case 'intersection':
    case 'omitted':
    case 'range':
    case 'reference':
    case 'single':
    case 'spilled':
    case 'spot':
    case 'table':
    case 'union':
      return false
  }
}
export function compileRegistration(
  name: string,
  expression: string,
  signature: Signature,
):
  | { readonly formula: string; readonly functions: readonly string[] }
  | Refusal<'bad_name' | 'invalid' | 'unsupported'> {
  const { parameters, returns, version } = signature
  const parts = name.split('_')
  if (
    parts.length !== 4 ||
    parts[0] !== 'AO' ||
    parts[1] !== signature.package ||
    Result.isFailure(readAs(signatureOf.fields.package, parts[2])) ||
    parts[3] !== 'v' + version
  )
    return refuse('bad_name', 'Use AO_' + signature.package + '_Function_v' + version + ' with your function name')
  const names = parameters.map((p) => p.name.toLowerCase())
  if (
    new Set(names).size !== names.length ||
    names.some((word) => word === 'aoresult' || whyBadName(word) !== undefined)
  )
    return refuse('bad_name', 'Use different parameter names that are not cell addresses or aoResult')
  const body = expression.slice(1)
  if (!expression.startsWith('=') || body.length > limits.characters)
    return refuse('invalid', 'Begin with = and use at most 512 characters in the expression')
  try {
    const tokens = tokensIn(body)
    if (tokens.length > limits.tokens || !approved(treeFrom(tokens), names))
      return refuse(
        'unsupported',
        'Use only the parameters, arithmetic, comparisons and these functions in at most 128 tokens. ' +
          operations.literals.join(', '),
      )
    const functions = [
      ...new Set(tokens.flatMap((token) => (token.kind === 'word' && token.called ? [token.text] : []))),
    ]
    const tests = parameters.map((p) => guard[p.type] + '(' + p.name + ')').join(',')
    const formula = '=LAMBDA(' + names.join(',') + startTests + tests + startBody + body + ending(returns)
    return { functions, formula }
  } catch (e) {
    if (e instanceof Unreadable) return refuse('invalid', 'Check the expression and its parentheses')
    throw e
  }
}

const ending = (returns: Signature['returns']) =>
  ',IF(' + guard[returns] + '(aoResult),aoResult,IF(ISERROR(aoResult),aoResult,#VALUE!))),#VALUE!))'
const startTests = ',IF(AND(',
  startBody = '),LET(aoResult,'
export function inspectRegistration(name: string, source: string) {
  const [, provider, , revision] = name.split('_')
  const tests = source.indexOf(startTests),
    body = source.indexOf(startBody)
  if (tests < 0 || body <= tests) return undefined
  const scalars = signatureOf.fields.returns.literals
  const returns = scalars.find((type) => source.endsWith(ending(type)))
  if (returns === undefined) return undefined
  const parameters = source
    .slice(tests + startTests.length, body)
    .split(',', limits.parameters + 1)
    .map((test) => {
      const type = scalars.find((kind) => test.startsWith(guard[kind] + '('))
      return type === undefined ? undefined : { type, name: test.slice(guard[type].length + 1, -1) }
    })
  const parsed = readAs(signatureOf, { package: provider, version: Number(revision?.slice(1)), parameters, returns })
  if (Result.isFailure(parsed)) return undefined
  const checked = compileRegistration(
    name,
    '=' + source.slice(body + startBody.length, -ending(returns).length),
    parsed.success,
  )
  if (!('formula' in checked) || checked.formula !== '=' + source) return undefined
  return { ...parsed.success, functions: checked.functions, limits: { ...limits } }
}
