import { child, type Element } from '@office/ooxml'
import { settingsOf, styleFor, tableEdge } from '../layout/draw-table.ts'
import { textAroundFor, themeFonts } from '../layout/page-work.ts'
import { paragraphsFor } from '../layout/paragraphs.ts'
import { paletteOf } from '../model/colour.ts'
import type { DeckReader } from '../model/deck.ts'
import { surroundings } from '../model/inherit.ts'
import { fillIn, readFill } from '../model/read-fill.ts'
import { cellsOf, gridOf, rowsOf } from '../model/table-cells.ts'
import { cellLook, ownBorder, type SideName } from '../model/table-look.ts'
import type { ownersOf } from '../model/table-shape.ts'
import { styleLayers } from '../model/text-layers.ts'

type Owners = ReturnType<typeof ownersOf>
type Owner = Owners[number][number]
type Edge = ReturnType<typeof tableEdge>
const across = { left: 'right', right: 'left', top: 'bottom', bottom: 'top' } as const
function visible(mine: Edge | undefined, next: Edge | undefined) {
  const edge = mine?.border !== undefined && (next?.border === undefined || mine.rank > next.rank) ? mine : next
  if (!edge || edge.border === undefined || edge.border === 'none')
    return { source: edge?.source ?? ('none' as const), kind: 'none' as const }
  return {
    source: edge.source,
    kind: 'line' as const,
    ...edge.border.ink,
    width: edge.border.width,
    dash: edge.border.dash,
  }
}

export function tableAppearance(deck: DeckReader, path: string, table: Element, owners: Owners, owner: Owner) {
  const around = surroundings(deck, path)
  if (!around) return undefined
  const palette = paletteOf(around)
  const warnings = new Set<string>()
  const note = (message: string) => {
    warnings.add(message)
  }
  const style = styleFor(table, { deck, note }),
    grid = rowsOf(table).map(cellsOf)
  const shape = { style, rows: grid.length, columns: gridOf(table).length, settings: child(table, 'a:tblPr') }
  if (owner.row + owner.down > shape.rows || owner.column + owner.across > shape.columns) return undefined
  const cell = grid[owner.row]?.[owner.column]
  if (!cell) return undefined
  const lookAt = (row: number, column: number) => cellLook(shape, row, column, around, palette)
  const look = lookAt(owner.row, owner.column)
  const current = child(cell, 'a:tcPr'),
    settings = settingsOf(current)
  const own = fillIn(current)
  const fill = own ? readFill(own, palette) : look.fill
  const source = own ? ('cell' as const) : fill ? ('style' as const) : ('none' as const)
  const text = textAroundFor(
    {
      deck,
      palette,
      fonts: themeFonts(around.theme),
      slideNumber: deck.slides.findIndex((entry) => entry.path === path) + 1,
      note,
    },
    '',
  )
  const paragraphs = paragraphsFor(child(cell, 'a:txBody') ?? cell, styleLayers(around, undefined, look.words), text)
  const runs = paragraphs.flatMap((p, i) =>
    p.runs.map(({ text, font, size, colour }) => ({
      text,
      font: font.family,
      bold: font.bold,
      italic: font.italic,
      size,
      colour,
      paragraph: i + 1,
    })),
  )
  function edge(y: number, x: number, side: SideName) {
    const anchor = owners[y]?.[x]
    if (!anchor) return undefined
    const far = side === 'right' || side === 'bottom'
    const layer = lookAt(anchor.row + (far ? anchor.down - 1 : 0), anchor.column + (far ? anchor.across - 1 : 0))
    const line =
      ownBorder(child(grid[y]?.[x], 'a:tcPr'), side, palette) ??
      ownBorder(child(grid[anchor.row]?.[anchor.column], 'a:tcPr'), side, palette)
    return tableEdge(side, line, layer.borders[side], layer.layers[side])
  }
  function border(side: SideName) {
    const vertical = side === 'left' || side === 'right'
    return Array.from({ length: vertical ? owner.down : owner.across }, (_, i) => {
      const y = owner.row + (vertical ? i : side === 'bottom' ? owner.down - 1 : 0),
        x = owner.column + (!vertical ? i : side === 'right' ? owner.across - 1 : 0)
      const otherY = y + (vertical ? 0 : side === 'top' ? -1 : 1),
        otherX = x + (!vertical ? 0 : side === 'left' ? -1 : 1)
      return visible(edge(y, x, side), edge(otherY, otherX, across[side]))
    })
  }
  const name = style?.attributes['styleName']
  return {
    ...(name === undefined ? {} : { style: name }),
    anchor: settings.anchor,
    margins: settings.insets,
    runs,
    fill: { source, kind: fill?.kind ?? ('none' as const), ...(fill?.kind === 'solid' ? fill.ink : {}) },
    borders: { left: border('left'), right: border('right'), top: border('top'), bottom: border('bottom') },
    ...(warnings.size === 0 ? {} : { warnings: [...warnings] }),
  }
}
