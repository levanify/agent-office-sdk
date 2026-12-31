import { turnedInto, readAs, namesInShort, type RawEdit } from '@office/core'
import { Result, Schema } from 'effect'

const naming = ['at', 'range', 'place', 'table', 'slide', 'sheet', 'from', 'where', 'links', 'name', 'title'] as const,
  longest = 400
const Said = turnedInto(Schema.Union([Schema.String, Schema.Finite]), String),
  Seat = turnedInto(Schema.Record(Schema.String, Said), (seat) =>
    Object.entries(seat)
      .map(([side, at]) => `${side} ${at}`)
      .join(' '),
  )
const Named = Schema.Union([Said, turnedInto(Schema.Array(Said), (all) => namesInShort(all)), Seat])
function placeIn(edit: RawEdit): string | undefined {
  for (const field of naming) {
    const said = readAs(Named, edit[field])
    if (Result.isSuccess(said)) return said.success
  }
  return undefined
}
export function editsInWords(edits: readonly RawEdit[]): string {
  const said = [...Map.groupBy(edits, (e) => e.edit)]
    .map(([name, all]) => {
      const places = [...new Set(all.flatMap((e) => placeIn(e) ?? []))]
      return places.length === 0
        ? `${name}${all.length === 1 ? '' : ` ${all.length} times`}`
        : `${name} ${namesInShort(places)}`
    })
    .join('; ')
  return said.length > longest ? `${said.slice(0, longest)}...` : said
}
