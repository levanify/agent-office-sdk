import { posix } from 'node:path'
import { isImportDeclaration, isNamedImports, isStringLiteral, ScriptKind, SyntaxKind } from 'typescript/ast'
import { API } from 'typescript/sync'

const modulePath = /^packages\/checks\/src\/[a-z0-9-]+\/[a-z0-9-]+(?:\.data)?\.tsx?$/
export function fixturesOf(file: string, text: string): ReadonlySet<string> {
  const found = new Set<string>()
  const api = new API()
  try {
    const source = api.createSourceFile(file, text, { scriptKind: file.endsWith('x') ? ScriptKind.TSX : ScriptKind.TS }).sourceFile
    for (const node of source.statements) {
      if (!isImportDeclaration(node) || !isStringLiteral(node.moduleSpecifier)) continue
      const clause = node.importClause, specifier = node.moduleSpecifier.text
      if (clause === undefined || clause.phaseModifier === SyntaxKind.TypeKeyword || !specifier.startsWith('.')) continue
      const names = clause.namedBindings
      if (clause.name === undefined && (names === undefined || (isNamedImports(names) && names.elements.every((entry) => entry.isTypeOnly)))) continue
      const path = posix.join(posix.dirname(file), specifier)
      const sibling = /^\.\/[a-z0-9-]+\.cases\.tsx?$/.test(specifier) && /^packages\/[a-z0-9-]+\/src\//.test(file)
      if (sibling || modulePath.test(path)) found.add(path)
    }
  } finally {
    api.close()
  }
  return found
}
