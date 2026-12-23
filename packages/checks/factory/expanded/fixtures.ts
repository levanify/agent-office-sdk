import { posix } from 'node:path'
import { isImportDeclaration, isNamedImports, isStringLiteral, SyntaxKind } from 'typescript/ast'
import { SourceTrees } from '../gate/source-tree.ts'

const modulePath = /^packages\/checks\/src\/[a-z0-9-]+\/[a-z0-9-]+(?:\.data)?\.tsx?$/
export async function fixturesOf(file: string, text: string): Promise<ReadonlySet<string>> {
  const found = new Set<string>()
  const trees = new SourceTrees()
  try {
    const source = await trees.read(file, text)
    for (const node of source.statements) {
      if (!isImportDeclaration(node) || !isStringLiteral(node.moduleSpecifier)) continue
      const clause = node.importClause,
        specifier = node.moduleSpecifier.text
      if (clause === undefined || clause.phaseModifier === SyntaxKind.TypeKeyword || !specifier.startsWith('.'))
        continue
      const names = clause.namedBindings
      if (
        clause.name === undefined &&
        (names === undefined || (isNamedImports(names) && names.elements.every((entry) => entry.isTypeOnly)))
      )
        continue
      const path = posix.join(posix.dirname(file), specifier)
      const sectionWidths =
        /^packages\/doc\/src\/read\/[a-z0-9-]+\.test\.ts$/.test(file) &&
        specifier === '../layout/section-widths.cases.ts'
      const sibling = /^\.\/[a-z0-9-]+\.cases\.tsx?$/.test(specifier) && /^packages\/[a-z0-9-]+\/src\//.test(file)
      const service =
        /^packages\/checks\/src\/beside-chat\/[a-z0-9-]+\.test\.tsx?$/.test(file) &&
        /^\.\.\/server\/[a-z0-9-]+\.cases\.tsx?$/.test(specifier)
      if (sibling || service || sectionWidths || modulePath.test(path)) found.add(path)
    }
  } finally {
    await trees.close()
  }
  return found
}
