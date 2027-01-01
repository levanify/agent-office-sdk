import { Result, Schema } from 'effect'
import { giving, readAs } from '@office/core'

const Cell = Schema.Record(Schema.String, Schema.Unknown),
  Cells = Schema.Array(Schema.Array(Cell)),
  Pictures = Schema.Array(giving({ picture: Schema.String }))
type CellTold = typeof Cell.Type
export interface ShortReply {
  readonly pictures: readonly string[]
  readonly told: Readonly<Record<string, unknown>>
}
function shortCell({ state, ...rest }: CellTold): Readonly<Record<string, unknown>> {
  const isUsual = state === 'empty' || state === 'typed' || (state === 'calculated' && rest['formula'] !== undefined)
  return isUsual ? rest : { state, ...rest }
}
function shortRow(row: readonly CellTold[]): readonly Readonly<Record<string, unknown>>[] {
  const cells = row.map(shortCell)
  return cells.slice(0, cells.findLastIndex((cell) => Object.keys(cell).length > 0) + 1)
}
export function shortReply(reply: Readonly<Record<string, unknown>>): ShortReply {
  const { picture, ...rest } = reply,
    cells = Result.getOrUndefined(readAs(Cells, reply['cells'])),
    several = Result.getOrUndefined(readAs(Pictures, reply['pictures']))
  return {
    pictures: typeof picture === 'string' ? [picture] : (several ?? []).map((one) => one.picture),
    told: {
      ...(typeof picture === 'string' ? rest : reply),
      ...(cells === undefined ? {} : { cells: cells.map(shortRow) }),
      ...(several === undefined ? {} : { pictures: several.map(({ picture: _bytes, ...words }) => words) }),
    },
  }
}
