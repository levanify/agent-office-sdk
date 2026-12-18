import { API } from 'typescript/sync'
import * as ast from 'typescript/ast'

export const ts = { ...ast, forEachChild: (node, visit) => node.forEachChild(visit) }
const api = new API()
export const parse = (name, text) => api.createSourceFile(name, text, { scriptKind: name.endsWith('x') ? ast.ScriptKind.TSX : ast.ScriptKind.TS }).sourceFile
