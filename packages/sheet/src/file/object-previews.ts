import { Schema } from 'effect'
import { UserText } from '@office/core'
import { oldPictures } from '@office/draw'
import { columnKey, mostColumns, mostRows, rowKey } from '../model/ids.ts'
import { Drawing } from '../model/sheet-parts.ts'
import type { OpenedFile } from './opened-file.ts'
import { given } from './sheet-source.ts'
const readDrawing = Schema.decodeUnknownSync(Drawing),
  readUserText = Schema.decodeUnknownSync(UserText)

interface Preview {
  readonly part: UserText
  readonly anchor: readonly number[]
}
const unitsPerPixel = 9_525
const shapeOf = (kept: string | undefined): string | undefined =>
  kept === undefined ? undefined : /<a14:compatExt\s[^>]*?spid="([^"]+)"/.exec(kept)?.[1]
const previewsOf = (file: OpenedFile, sheet: string): ReadonlyMap<string, Preview> =>
  new Map(
    file.related(sheet, 'vmlDrawing').flatMap(({ target }): readonly (readonly [string, Preview])[] => {
      const images = new Map(file.related(target, 'image').map((r): readonly [string, string] => [r.id, r.target]))
      return images.size === 0
        ? []
        : oldPictures(file.parts.text(target) ?? '').flatMap(
            ({ shape, relation, anchor }): readonly (readonly [string, Preview])[] => {
              const part = images.get(relation)
              return part === undefined || anchor === undefined ? [] : [[shape, { part: readUserText(part), anchor }]]
            },
          )
    }),
  )
const within = (n: number | undefined, most: number): number => Math.min(most, Math.max(0, Math.round(n ?? 0)) + 1)
const corner = ([column, right, row, down]: readonly number[]): unknown => ({
  row: rowKey(within(row, mostRows)),
  column: columnKey(within(column, mostColumns)),
  right: Math.max(0, right ?? 0) * unitsPerPixel,
  down: Math.max(0, down ?? 0) * unitsPerPixel,
})

export function withPreviews(
  file: OpenedFile,
  sheet: string,
  drawings: readonly Drawing[],
  number: number,
): readonly Drawing[] {
  const previews = previewsOf(file, sheet)
  if (previews.size === 0) return drawings
  const known = new Set(drawings.map((d) => shapeOf(d.kept)))
  return [
    ...drawings.map((d) => {
      const shape = d.kind === 'kept' ? shapeOf(d.kept) : undefined
      return shape === undefined ? d : { ...d, ...given('part', previews.get(shape)?.part) }
    }),
    ...[...previews]
      .filter(([shape]) => !known.has(shape))
      .map(([, { part, anchor }], i) =>
        readDrawing({
          id: `g_${number}o${i}`,
          anchor: { from: corner(anchor), to: corner(anchor.slice(4)), follows: 'place' },
          kind: 'kept',
          name: `Object ${i + 1}`,
          part,
        }),
      ),
  ]
}
