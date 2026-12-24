import { besideChart, besideIds, besideName, isStyleRelation, styleChange, type PartBeside } from '@office/draw'
import type { Element, Relation } from '@office/ooxml'
import type { Doc } from './doc.ts'

export interface BesideAsked {
  readonly name: string
  readonly given: readonly PartBeside[] | undefined
}
export function withBeside(
  doc: Doc,
  chart: Element,
  relations: readonly Relation[],
  { name, given }: BesideAsked,
): readonly Relation[] {
  const put = (parts: readonly PartBeside[]): readonly Relation[] => {
    const ids = besideIds(parts)
    return parts.map((b, i) => {
      const target = `word/charts/${besideName(b.relation)}-${name}.xml`
      doc.putPart(target, { type: b.content, relations: [], content: { kind: 'bytes', bytes: b.bytes } })
      return { id: ids[i] ?? '', type: b.relation, target, external: false }
    })
  }
  if (given !== undefined) return [...relations, ...put(besideChart(chart, given))]
  const held = relations.flatMap(({ id, type, target }) => {
      const content = isStyleRelation(type) ? doc.part(target)?.type : undefined,
        bytes = content === undefined ? undefined : doc.media(target)?.bytes
      return content === undefined || bytes === undefined ? [] : [{ relation: type, content, bytes, id, target }]
    }),
    { gone, missing } = styleChange(chart, held)
  for (const { target } of gone) doc.putPart(target, undefined)
  return [...relations.filter((r) => !gone.some((g) => g.id === r.id)), ...put(missing)]
}
