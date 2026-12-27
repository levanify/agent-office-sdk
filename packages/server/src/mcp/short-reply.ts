import { z } from 'zod'

const Cell = z.looseObject({ state: z.string(), formula: z.string().optional() }),
  Cells = z.array(z.array(Cell)),
  Pictures = z.array(z.looseObject({ picture: z.string() }))
type CellTold = z.output<typeof Cell>
export interface ShortReply {
  readonly pictures: readonly string[]
  readonly told: Readonly<Record<string, unknown>>
}
function shortCell({ state, ...rest }: CellTold): Readonly<Record<string, unknown>> {
  const isUsual = state === 'empty' || state === 'typed' || (state === 'calculated' && rest.formula !== undefined)
  return isUsual ? rest : { state, ...rest }
}
function shortRow(row: readonly CellTold[]): readonly Readonly<Record<string, unknown>>[] {
  const cells = row.map(shortCell)
  return cells.slice(0, cells.findLastIndex((cell) => Object.keys(cell).length > 0) + 1)
}
export function shortReply(reply: Readonly<Record<string, unknown>>): ShortReply {
  const { picture, ...rest } = reply,
    cells = Cells.safeParse(reply['cells']).data,
    several = Pictures.safeParse(reply['pictures']).data
  return {
    pictures: typeof picture === 'string' ? [picture] : (several ?? []).map((one) => one.picture),
    told: {
      ...(typeof picture === 'string' ? rest : reply),
      ...(cells === undefined ? {} : { cells: cells.map(shortRow) }),
      ...(several === undefined ? {} : { pictures: several.map(({ picture: _bytes, ...words }) => words) }),
    },
  }
}
