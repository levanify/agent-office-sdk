import * as ast from 'typescript/ast'
import { SourceTrees, type Node, type Source } from './source-tree.ts'

const isCase = /^(it|test)(\.each\b[\s\S]*)?$/, isGroup = /^describe(\.each\b[\s\S]*)?$/
interface Call { readonly kind: 'case' | 'group'; readonly name: string; readonly body: readonly Node[] }
function callIn(statement: Node): Call | undefined {
  if (!ast.isExpressionStatement(statement) || !ast.isCallExpression(statement.expression)) return undefined
  const { expression, arguments: given } = statement.expression, called = expression.getText(), [name, ...rest] = given, work = rest.find((part) => ast.isArrowFunction(part) || ast.isFunctionExpression(part))
  if (name === undefined || !isCase.test(called) && !isGroup.test(called)) return undefined
  return { kind: isCase.test(called) ? 'case' : 'group', name: `${called} ${name.getText()}`, body: work?.body !== undefined && ast.isBlock(work.body) ? work.body.statements : [] }
}
const holdsCases = (node: Node): boolean => { const found = { any: false }, look = (n: Node): void => { if (ast.isCallExpression(n) && (isCase.test(n.expression.getText()) || isGroup.test(n.expression.getText()))) found.any = true; n.forEachChild(look) }; look(node); return found.any }
const isLoopOfCases = (node: Node): boolean => (ast.isForOfStatement(node) || ast.isForStatement(node)) && holdsCases(node)
const isPlain = (node: Node): boolean => ast.isImportDeclaration(node) || ast.isFunctionDeclaration(node) || ast.isInterfaceDeclaration(node) || ast.isTypeAliasDeclaration(node) || ast.isClassDeclaration(node) || ast.isVariableStatement(node) && (node.declarationList.flags & ast.NodeFlags.Const) !== 0

function imported(nodes: readonly Node[]): ReadonlySet<string> {
  return new Set(nodes.filter(ast.isImportDeclaration).flatMap((node) => {
    const from = node.moduleSpecifier.getText(), clause = node.importClause, named = clause?.namedBindings
    return [from, ...(clause?.name === undefined ? [] : [`${from} default ${clause.name.getText()}`]), ...(named === undefined ? [] : ast.isNamedImports(named) ? named.elements.map((e) => `${from} ${e.getText()}`) : [`${from} ${named.getText()}`])]
  }))
}
function declared(node: Node): readonly string[] {
  if (ast.isImportDeclaration(node)) { const named = node.importClause?.namedBindings; return [node.importClause?.name?.getText() ?? [], named === undefined ? [] : ast.isNamedImports(named) ? named.elements.map((e) => e.name.getText()) : named.name.getText()].flat() }
  if (ast.isVariableStatement(node)) return node.declarationList.declarations.flatMap((d) => d.name.getText().match(/[\w$]+/g) ?? [])
  return (ast.isFunctionDeclaration(node) || ast.isClassDeclaration(node)) && node.name !== undefined ? [node.name.getText()] : []
}
const textOf = (node: Node): string => node.getText()
const mentioned = (text: string): ReadonlySet<string> => new Set(text.match(/[A-Za-z_$][\w$]*/g))

function compare(before: readonly Node[], after: readonly Node[], where: string, whole: ReadonlySet<string>): readonly string[] {
  const problems: string[] = [], names = imported(before), namesNow = imported(after), left = after.filter((n) => !ast.isImportDeclaration(n))
  for (const name of names) if (!namesNow.has(name)) problems.push(`${where}the import ${name} is gone`)
  for (const old of before.filter((n) => !ast.isImportDeclaration(n))) {
    const call = callIn(old), at = left.findIndex((now) => textOf(now) === textOf(old) || call?.kind === 'group' && callIn(now)?.name === call.name), [now] = at === -1 ? [] : left.splice(at, 1)
    if (now === undefined) problems.push(`${where}${call === undefined ? textOf(old).slice(0, 80) : call.name.slice(0, 160)} was changed or removed`)
    else if (call !== undefined && textOf(now) !== textOf(old)) problems.push(...compare(call.body, callIn(now)?.body ?? [], `${call.name}: `, whole))
  }
  for (const added of left) if (callIn(added) === undefined && !isLoopOfCases(added) && !isPlain(added)) problems.push(`${where}"${textOf(added).slice(0, 80)}" also reaches the cases that were there`)
  const isNewImport = (node: Node): boolean => ast.isImportDeclaration(node) && [...imported([node])].some((name) => !names.has(name)), wasImported = new Set(before.flatMap((node) => (ast.isImportDeclaration(node) ? declared(node) : [])))
  for (const node of [...left, ...after.filter(isNewImport)]) for (const name of declared(node)) if (whole.has(name) && !(ast.isImportDeclaration(node) && wasImported.has(name))) problems.push(`${where}the new ${name} takes the place of one that other cases use`)
  return problems
}
const statements = (source: Source): readonly Node[] => [...source.statements]
export async function changedCases(path: string, before: string, after: string): Promise<readonly string[]> {
  const trees = new SourceTrees()
  try { return compare(statements(await trees.read(path, before)), statements(await trees.read(path, after)), '', mentioned(before)) } finally { await trees.close() }
}
