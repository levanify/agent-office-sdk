import { readAs, type RawEdit } from '@office/core'
import type { HasMargin } from '@office/draw'
import { Result, Schema } from 'effect'

const Reviewed = Schema.Struct({
  links: Schema.Tuple([Schema.String]),
  sourceRevisions: Schema.Tuple([Schema.Struct({ artifact: Schema.String, revision: Schema.Int })]),
})

export function tableScope(
  reader: HasMargin,
  at: string,
  reviewed?: { readonly artifact: string; readonly revision: number },
): string | undefined {
  const links = reader.margin.links.filter((l) => l.at.startsWith(at + '/'))
  if (links.length === 0 || (reviewed !== undefined && links.some((l) => l.artifact !== reviewed.artifact)))
    return undefined
  return JSON.stringify([at, links.map((l) => [l.id, l.artifact, l.address, reviewed?.revision ?? l.revision])])
}

export function refreshScope(reader: HasMargin, edits: readonly RawEdit[]): string | undefined {
  if (edits.length !== 1 || edits[0]?.edit !== 'updateLinks') return undefined
  const found = readAs(Reviewed, edits[0])
  return Result.isSuccess(found)
    ? tableScope(reader, found.success.links[0], found.success.sourceRevisions[0])
    : undefined
}
