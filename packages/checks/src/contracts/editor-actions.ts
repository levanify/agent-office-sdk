import { Result } from 'effect'
import { globSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { readAs, actions } from '@office/core'
import * as ast from 'typescript/ast'
import { SourceTrees } from '../../factory/gate/source-tree.ts'
import type { Decisions } from './editor-actions.data.ts'

type Editor = 'sheet' | 'deck' | 'doc'
interface Command {
  readonly name: string
  readonly requires: readonly string[]
  readonly writes: boolean
  readonly calls: readonly string[]
}
interface Inventory {
  readonly commands: readonly Command[]
  readonly buttons: ReadonlySet<string>
  readonly hints: ReadonlySet<string>
  readonly made: ReadonlySet<string>
  readonly called: ReadonlySet<string>
}
function walk(node: ast.Node, see: (n: ast.Node) => void): void {
  see(node)
  node.forEachChild((child) => {
    walk(child, see)
  })
}
function text(node: ast.Node | undefined): string {
  if (node === undefined || !ast.isStringLiteral(node)) throw Error('Expected a literal edit name')
  return node.text
}
function builders(source: ast.SourceFile) {
  const made = new Map<string, string>()
  for (const statement of source.statements) {
    if (!ast.isVariableStatement(statement)) continue
    for (const declaration of statement.declarationList.declarations) {
      const init = declaration.initializer
      if (init === undefined) continue
      walk(init, (n) => {
        if (ast.isPropertyAssignment(n) && n.name.getText() === 'edit')
          made.set(declaration.name.getText(), text(n.initializer))
        if (ast.isCallExpression(n) && n.expression.getText() === 'said')
          made.set(declaration.name.getText(), text(n.arguments[0]))
      })
    }
  }
  return made
}
function imported(source: ast.SourceFile, made: ReadonlyMap<string, string>) {
  const aliases = new Map<string, string>()
  for (const statement of source.statements) {
    if (!ast.isImportDeclaration(statement)) continue
    const named = statement.importClause?.namedBindings
    if (named === undefined || !ast.isNamedImports(named)) continue
    const path = text(statement.moduleSpecifier)
    if (!path.endsWith('/raw-edits.ts') && !path.endsWith('/chart-edits.ts') && path !== '@office/draw/editor') continue
    for (const item of named.elements) {
      const operation = made.get((item.propertyName ?? item.name).getText())
      if (operation !== undefined) aliases.set(item.name.getText(), operation)
    }
  }
  return aliases
}
function inspectCommand(entry: ast.Node, editor: Editor, aliases: ReadonlyMap<string, string>): Command {
  if (
    !ast.isPropertyAssignment(entry) ||
    !ast.isIdentifier(entry.name) ||
    !ast.isObjectLiteralExpression(entry.initializer)
  )
    throw new SyntaxError('Expected a named editor command')
  const name = entry.name.getText(),
    requires = new Set<string>(),
    calls = new Set<string>()
  let writes = false,
    run = false
  for (const part of entry.initializer.properties) {
    if (!ast.isPropertyAssignment(part)) throw Error('Unsupported command field in ' + name)
    const key = part.name.getText()
    if (key === (editor === 'sheet' ? 'needs' : 'uses')) requires.add(text(part.initializer))
    if (key !== 'run') continue
    run = true
    if (ast.isIdentifier(part.initializer)) calls.add(part.initializer.getText())
    else if (!ast.isArrowFunction(part.initializer)) throw new SyntaxError('Unsupported command handler ' + name)
    walk(part.initializer, (n) => {
      if (!ast.isCallExpression(n)) return
      const called = n.expression.getText()
      calls.add(called.split('.').at(-1) ?? called)
      const operation = aliases.get(called)
      if (operation !== undefined) requires.add(operation)
      if (/\.(edit|editNew|turnBack|restyle|restyleParagraphs|typeIn)$/.test(called)) writes = true
    })
  }
  if (!run) throw Error('Missing command handler for ' + name)
  return { name, requires: [...requires], writes, calls: [...calls] }
}
export function readCommands(
  source: ast.SourceFile,
  editor: Editor,
  aliases: ReadonlyMap<string, string>,
): readonly Command[] {
  for (const statement of source.statements) {
    if (!ast.isVariableStatement(statement)) continue
    for (const declaration of statement.declarationList.declarations) {
      if (declaration.name.getText() !== 'commands' || declaration.initializer === undefined) continue
      const value = declaration.initializer
      const list = ast.isAsExpression(value) ? value.expression : value
      if (!ast.isObjectLiteralExpression(list)) throw Error('Expected an editor command table')
      return list.properties.map((entry) => inspectCommand(entry, editor, aliases))
    }
  }
  throw Error('Missing editor command table')
}
export async function inventory(editor: Editor): Promise<Inventory> {
  const trees = new SourceTrees()
  const root = join(import.meta.dirname, '../../..')
  const directory = join(root, editor, 'src/editor'),
    charts = join(root, 'draw/src/editor/chart-panel')
  const made = new Map<string, string>(),
    called = new Set<string>(),
    buttons = new Set<string>(),
    hints = new Set<string>()
  let commands: readonly Command[] = []
  try {
    for (const path of [join(directory, 'raw-edits.ts'), join(charts, 'chart-edits.ts')]) {
      for (const [name, operation] of builders(await trees.read(path, readFileSync(path, 'utf8'))))
        made.set(name, operation)
    }
    for (const dir of [directory, charts]) {
      for (const file of globSync('**/*.{ts,tsx}', { cwd: dir })) {
        if (/\.(test|cases)\.tsx?$/.test(file) || file === 'chart-edits.ts' || file === 'raw-edits.ts') continue
        const path = join(dir, file),
          content = readFileSync(path, 'utf8')
        const source = await trees.read(path, content),
          aliases = imported(source, made)
        if (file === 'commands.ts') commands = readCommands(source, editor, aliases)
        walk(source, (n) => {
          if (ast.isJsxSelfClosingElement(n) && n.tagName.getText() === 'Do') {
            const attribute = n.attributes.properties.find(
              (prop) => ast.isJsxAttribute(prop) && prop.name.getText() === 'name',
            )
            if (attribute === undefined || !ast.isJsxAttribute(attribute))
              throw new SyntaxError('Missing toolbar binding')
            buttons.add(text(attribute.initializer))
          }
          if (ast.isCallExpression(n)) {
            const [first] = n.arguments
            if (n.expression.getText().endsWith('.can') && first !== undefined && ast.isStringLiteral(first))
              hints.add(first.text)
            const operation = aliases.get(n.expression.getText())
            if (operation !== undefined) called.add(operation)
          }
          if (ast.isPropertyAssignment(n) && n.name.getText() === 'edit' && ast.isStringLiteral(n.initializer))
            called.add(n.initializer.text)
        })
      }
    }
    return { commands, buttons, hints, made: new Set(made.values()), called }
  } finally {
    await trees.close()
  }
}
function screenOnly(route: string, calls: readonly string[]): boolean {
  const operations: Readonly<Record<string, readonly string[]>> = {
    'screen.selection': ['choose', 'chooseAll', 'selectAll', 'wholeSheet', 'tableSize', 'elementOf'],
    'screen.navigation': ['beside'],
    'screen.zoom': ['setZoom'],
  }
  const allowed = operations[route]
  return allowed !== undefined && calls.length > 0 && calls.every((call) => allowed.includes(call))
}
export function problems(
  found: Inventory,
  routes: Decisions,
  controls: Decisions,
  registered: readonly string[],
  outside: readonly string[],
): readonly string[] {
  const issues: string[] = []
  const names = new Set<string>()
  for (const command of found.commands) {
    const { name, requires, writes } = command
    if (names.has(name)) issues.push('Repeated command ' + name)
    names.add(name)
    const via = routes[name]
    if (via === undefined) {
      issues.push('Unmapped command ' + name)
      continue
    }
    for (const required of requires) if (!via.includes(required)) issues.push(name + ' requires ' + required)
    const local = via.find((v) => v.startsWith('screen.'))
    if (local !== undefined && (via.length !== 1 || writes || requires.length > 0 || !screenOnly(local, command.calls)))
      issues.push('Invalid screen exclusion ' + name)
    if (writes && !via.some((v) => v === 'undo' || registered.includes(v))) issues.push('Unmapped write ' + name)
  }
  for (const name of Object.keys(routes)) if (!names.has(name)) issues.push('Missing command ' + name)
  for (const button of found.buttons) if (!names.has(button)) issues.push('Unmapped toolbar button ' + button)
  const mapped = new Set<string>()
  for (const op of [...Object.values(routes), ...Object.values(controls)].flat()) {
    if (op.startsWith('screen.')) continue
    if (op === 'session') {
      if (
        Result.isFailure(
          readAs(actions.session.input, { id: 'a_1', changeId: 'g1-test', command: { action: 'inspect' } }),
        )
      )
        issues.push('Missing presentation session')
    } else if (op === 'undo') {
      if (Result.isFailure(readAs(actions.undo.input, { of: ['c_1'], changeId: 'g1-test' })))
        issues.push('Missing undo route')
    } else if (op.startsWith('fetch.')) {
      const what = op.slice(6)
      if (Result.isFailure(readAs(actions.fetch.input, { id: 'a_1', what }))) issues.push('Missing read ' + what)
    } else mapped.add(op)
  }
  for (const name of new Set([...mapped, ...found.made, ...found.called, ...found.hints, ...outside]))
    if (!registered.includes(name)) issues.push('Unregistered edit ' + name)
  for (const name of registered) {
    if (outside.includes(name)) {
      if (mapped.has(name) || found.called.has(name)) issues.push('Stale exception ' + name)
    } else {
      if (!mapped.has(name)) issues.push('Unclassified edit ' + name)
      if (!found.made.has(name)) issues.push('No editor builder ' + name)
      if (!found.called.has(name)) issues.push('No editor use ' + name)
    }
  }
  return issues
}
