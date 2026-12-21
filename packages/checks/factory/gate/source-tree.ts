import { API } from 'typescript/async'
import * as ast from 'typescript/ast'

export type Source = ast.SourceFile
export type Node = ast.Node
export class SourceTrees {
  readonly #api = new API()
  async read(path: string, text: string): Promise<Source> { return (await this.#api.createSourceFile(path, text, { scriptKind: path.endsWith('x') ? ast.ScriptKind.TSX : ast.ScriptKind.TS })).sourceFile }
  close(): Promise<void> { return this.#api.close() }
}
