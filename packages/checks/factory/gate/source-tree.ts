import { API } from 'typescript/sync'
import * as ast from 'typescript/ast'

export type Source = ast.SourceFile
export type Node = ast.Node
export class SourceTrees {
  readonly #api = new API()
  read(path: string, text: string): Source { return this.#api.createSourceFile(path, text, { scriptKind: path.endsWith('x') ? ast.ScriptKind.TSX : ast.ScriptKind.TS }).sourceFile }
  close(): void { this.#api.close() }
}
