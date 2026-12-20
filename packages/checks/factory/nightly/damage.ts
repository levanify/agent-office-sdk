import { readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import * as ast from 'typescript/ast'
import type { Place } from '../closed/fresh-copy.ts'
import type { Allowed } from '../closed/run-closed.ts'
import { runTests } from '../gate/test-results.ts'
import { SourceTrees, type Node } from '../gate/source-tree.ts'

export interface Damage { readonly file: string; readonly line: number; readonly from: number; readonly to: number; readonly was: string; readonly now: string }
const other: Readonly<Record<string, string>> = { '<': '<=', '<=': '<', '>': '>=', '>=': '>', '+': '-', '-': '+', '*': '/', '/': '*', '===': '!==', '!==': '===', '&&': '||', '||': '&&' }

export async function damagesIn(file: string, text: string): Promise<readonly Damage[]> {
  const trees = new SourceTrees(), found: Damage[] = [], lineOf = (at: number): number => text.slice(0, at).split('\n').length
  const add = (node: Node, now: string): void => { const from = node.getStart(), to = node.getEnd(); found.push({ file, from, to, line: lineOf(from), was: text.slice(from, to), now }) }
  const look = (node: Node): void => {
    if (ast.isTypeNode(node) || ast.isImportDeclaration(node)) return
    if (ast.isBinaryExpression(node)) { const now = other[node.operatorToken.getText()]; if (now !== undefined) add(node.operatorToken, now) }
    if (ast.isNumericLiteral(node)) add(node, String(Number(node.getText().replaceAll('_', '')) + 1))
    if (node.kind === ast.SyntaxKind.TrueKeyword) add(node, 'false')
    if (node.kind === ast.SyntaxKind.FalseKeyword) add(node, 'true')
    if (ast.isCallExpression(node) && node.expression.getText() === 'refuse') add(node, 'undefined')
    node.forEachChild(look)
  }
  try { look(await trees.read(file, text)) } finally { await trees.close() }
  return found
}
export function someOf<T>(all: readonly T[], most: number, seed: number): readonly T[] {
  const left = [...all], chosen: T[] = []
  for (let n = seed; left.length > 0 && chosen.length < most;) { n = (Math.imul(n, 1_103_515_245) + 12_345) >>> 0; chosen.push(...left.splice(n % left.length, 1)) }
  return chosen
}
export interface Tried { readonly damage: Damage; readonly noticed: boolean }
interface Wishes { readonly allowed?: Allowed; readonly workers?: number; readonly until?: number; readonly tell?: (tried: Tried) => void }
export async function tryDamages(place: Place, damages: readonly Damage[], { allowed = {}, workers = 2, until = Number.POSITIVE_INFINITY, tell = () => undefined }: Wishes = {}): Promise<readonly Tried[]> {
  const tried: Tried[] = []
  for (const damage of damages) {
    if (Date.now() > until) break
    const at = join(place.folder, damage.file), text = await readFile(at, 'utf8')
    await writeFile(at, `${text.slice(0, damage.from)}${damage.now}${text.slice(damage.to)}`)
    const noticed = await runTests(place, { files: [damage.file], related: true, workers, allowed: { minutes: 10, ...allowed } }).then((results) =>
      [...results.values()].some((one) => one.state === 'failed' && one.says.startsWith('AssertionError: '))).finally(() => writeFile(at, text))
    const one = { damage, noticed }
    tried.push(one)
    tell(one)
  }
  return tried
}
