import { API } from 'typescript/async'
import * as ast from 'typescript/ast'

export const ts = { ...ast, forEachChild: (node, visit) => node.forEachChild(visit) }
const api = new API()
export const closeParser = () => api.close()
export const parse = async (name, text) => (await api.createSourceFile(name, text, { scriptKind: name.endsWith('x') ? ast.ScriptKind.TSX : ast.ScriptKind.TS })).sourceFile
