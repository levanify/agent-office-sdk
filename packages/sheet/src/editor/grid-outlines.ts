import type { Frame } from '@office/draw'
import { boxIn } from '../model/boxes.ts'
import type { Box } from '../model/address.ts'
import { readAreaName } from '../model/place.ts'
import { wholeMerges } from './ground.ts'
import { referencesInText, wordsIn } from './formula-words.ts'
import { gridColours as colours, referenceColours } from './grid-colours.data.ts'
import { choiceOfKeys } from './choice-keys.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick } from './states/choosing.ts'
import { cellsUnder } from './drawings-here.ts'
import { fillBox, movedBox } from './states/dragging.ts'
import { fieldOf } from './states/sheet-editor.ts'

export interface Outline {
  readonly box: Box
  readonly colour: string
  readonly width: number
  readonly dash?: readonly number[]
  readonly fill?: string
  readonly name?: string | undefined
  readonly frame?: Frame
}

export function outlinesOf(view: SheetView): readonly Outline[] {
  const { state, sheet, book } = view,
    field = fieldOf(state),
    outlines: Outline[] = [],
    held = view.host.view()
  for (const person of held.people) {
    const name = view.tags.has(person)
      ? held.held.get(person.place ?? '')?.connection === person.connection
        ? `${person.name} is typing`
        : person.name
      : undefined
    const drawn =
      person.connection === held.me?.connection
        ? undefined
        : view.measured().marks.drawings.find((d) => d.drawing.id === person.place)
    if (drawn !== undefined) {
      outlines.push({
        box: cellsUnder(view.measured().metrics, drawn.frame),
        frame: drawn.frame,
        colour: person.colour,
        width: 2,
        name,
      })
      continue
    }
    const named =
      person.connection === held.me?.connection || person.place === undefined
        ? undefined
        : readAreaName(person.place.split('/').slice(0, 3).join('/'))
    if (named?.sheet !== sheet.id || named.rows === undefined || named.columns === undefined) continue
    const box = boxIn(sheet, {
      fromRow: named.rows.from,
      toRow: named.rows.to,
      fromColumn: named.columns.from,
      toColumn: named.columns.to,
    })
    if (box !== undefined) outlines.push({ box, colour: person.colour, width: 2, name })
  }
  const { copied } = view
  if (copied?.sheet === sheet.id)
    for (const pick of choiceOfKeys(sheet, copied.keys).picks)
      outlines.push({
        box: wholeMerges(view.ground, boxOfPick(pick)),
        colour: colours.copied,
        width: 1.5,
        dash: [5, 3],
      })
  if (field !== undefined)
    for (const { address, colour } of referencesInText(wordsIn(field.text))) {
      const on = address.sheet === undefined ? view.sheetOf(field.sheet) : book.sheetNamed(address.sheet),
        ink = referenceColours[colour % referenceColours.length] ?? referenceColours[0]
      if (on?.id === sheet.id && address.box !== undefined)
        outlines.push({ box: wholeMerges(view.ground, address.box), colour: ink, width: 1.5, fill: `${ink}12` })
    }
  if (state.doing.kind === 'dragging') {
    const { drag } = state.doing,
      box = drag.kind === 'fill' ? fillBox(drag)?.box : drag.kind === 'move' ? movedBox(drag) : undefined
    if (box !== undefined) outlines.push({ box, colour: colours.accent, width: 2, dash: [3, 2] })
  }
  return outlines
}
