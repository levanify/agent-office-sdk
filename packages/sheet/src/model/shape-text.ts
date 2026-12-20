import { child, everyElement, readXml, textOf } from '@office/ooxml'
import type { Drawing } from './sheet-parts.ts'

export function textInShape(d: Drawing): string | undefined {
  const tree = d.kind === 'kept' && d.kept !== undefined ? readXml(d.kept) : undefined
  const body = child(child(tree, 'xdr:sp'), 'xdr:txBody')
  return body === undefined ? undefined : [...everyElement(body)].filter((e) => e.name === 'a:p').map((p) => textOf(p)).join('\n')
}
