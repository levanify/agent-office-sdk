import { namesInShort, type RawEdit } from '@office/core'
import { z } from 'zod'

const naming = ['at', 'range', 'place', 'table', 'slide', 'sheet', 'from', 'where', 'links', 'name', 'title'] as const, longest = 400
const Said = z.union([z.string(), z.number()]).transform(String), Seat = z.record(z.string(), Said).transform((seat) => Object.entries(seat).map(([side, at]) => `${side} ${at}`).join(' '))
const Named = z.union([Said, z.array(Said).transform((all) => namesInShort(all)), Seat])
function placeIn(edit: RawEdit): string | undefined {
  for (const field of naming) { const said = Named.safeParse(edit[field]); if (said.success) return said.data }
  return undefined
}
export function editsInWords(edits: readonly RawEdit[]): string {
  const said = [...Map.groupBy(edits, (e) => e.edit)].map(([name, all]) => { const places = [...new Set(all.flatMap((e) => placeIn(e) ?? []))]; return places.length === 0 ? `${name}${all.length === 1 ? '' : ` ${all.length} times`}` : `${name} ${namesInShort(places)}` }).join('; ')
  return said.length > longest ? `${said.slice(0, longest)}...` : said
}
