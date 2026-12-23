import { firstSlideNumber } from '../model/slide-numbers.ts'
import { matrixOf, mayOpen, rectangle, type Frame, type Instruction, type ParagraphCache } from '@office/draw'
import { at, child, type Element } from '@office/ooxml'
import { paletteOf } from '../model/colour.ts'
import type { DeckReader } from '../model/deck.ts'
import { surroundings } from '../model/inherit.ts'
import { onSlide, outline, readTransform, transformOf, type ShapePosition } from '../model/position.ts'
import { slideBackground } from '../model/slide-background.ts'
import { readReference } from '../model/relations.ts'
import { aboutShape, idOfShape, shapeElements, shownChoice, treeRoot } from '../model/shape-tree.ts'
import { placeholderOf } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { tableIn } from '../model/table-ids.ts'
import { diagramGroup, drawChartFrame, objectPicture, unknownFrame } from './draw-frame.ts'
import { drawShape } from './draw-shape.ts'
import { drawTable } from './draw-table.ts'
import { filled, owned } from './paint-fill.ts'
import { paintingFor, themeFonts, type PageWork } from './page-work.ts'
import type { KnownShape, PlacedShape } from './placed-shape.ts'

export type { PlacedShape } from './placed-shape.ts'
export interface DrawnPage {
  readonly background: readonly Instruction[]
  readonly behind: readonly PlacedShape[]
  readonly shapes: readonly PlacedShape[]
  readonly notExact: readonly string[]
}

function frameOf(
  shown: Element,
  groups: readonly Element[],
  of: string,
  work: PageWork,
): Omit<PlacedShape, 'id' | 'place'> | undefined {
  const transform = transformOf(shown),
    table = tableIn(shown)
  if (transform === undefined) return undefined
  const position = onSlide(readTransform(transform), groups)
  if (table !== undefined) {
    const drawn = drawTable(table, position.x, position.y, of, work)
    return {
      position: { ...position, height: drawn.height },
      instructions: [{ kind: 'group', matrix: [1, 0, 0, 1, 0, 0], inside: drawn.instructions, ...owned(of) }],
      cells: drawn.cells,
    }
  }
  const local = (inside: readonly Instruction[]): readonly Instruction[] => [
      { kind: 'group', matrix: matrixOf(position), inside, ...owned(of) },
    ],
    uri = at(shown, 'a:graphic', 'a:graphicData')?.attributes['uri'] ?? ''
  if (uri.endsWith('/chart') || uri.endsWith('/chartex')) {
    const { instructions, targets } = drawChartFrame(shown, position, of, work)
    return { position, instructions: local(instructions), targets }
  }
  const diagram = diagramGroup(shown, work),
    poster = objectPicture(shown)
  const within =
    diagram === undefined ? [] : shapesIn(diagram, [...groups, diagram], of, work).flatMap((s) => s.instructions)
  if (within.length > 0) return { position, instructions: within }
  const pictured =
    poster === undefined
      ? undefined
      : drawShape(
          {
            shape: {
              ...poster,
              children: poster.children.map((c) =>
                typeof c === 'string' || c.name !== 'p:spPr'
                  ? c
                  : {
                      ...c,
                      children: [
                        { ...transform, name: 'a:xfrm' },
                        ...c.children.filter((d) => typeof d === 'string' || d.name !== 'a:xfrm'),
                      ],
                    },
              ),
            },
            groups,
            of,
          },
          work,
        )
  return pictured === undefined
    ? { position, instructions: local(unknownFrame(shown, position, of, work)) }
    : { position, instructions: pictured.instructions }
}
function linkOver(shape: Element, position: ShapePosition, { deck }: PageWork): readonly Instruction[] {
  const reference = readReference(child(aboutShape(shape), 'a:hlinkClick')?.attributes['r:id'])
  if (reference === undefined) return []
  const number = deck.slides.findIndex((s) => s.path === reference.target) + 1,
    { x, y, width, height } = outline(position),
    to = reference.external
      ? mayOpen(reference.target)
        ? reference.target
        : undefined
      : number > 0
        ? `#${number}`
        : undefined
  return to === undefined ? [] : [{ kind: 'link', frame: { x, y, width, height }, to }]
}
const isHidden = (shape: Element): boolean => {
  const about = aboutShape(shape)
  return about?.attributes['hidden'] === '1' || about?.attributes['hidden'] === 'true'
}
function shapesIn(
  parent: Element,
  groups: readonly Element[],
  fixed: string | undefined,
  work: PageWork,
  slide = '',
  own = true,
): readonly PlacedShape[] {
  return shapeElements(parent).flatMap((shape): readonly PlacedShape[] => {
    const shown = shownChoice(shape),
      id = idOfShape(shape),
      place = fixed ?? (id === undefined ? '' : `${slide}/${id}`)
    if (shown === undefined || isHidden(shape) || (!own && placeholderOf(shown) !== undefined)) return []
    if (shown.name === 'p:grpSp') return shapesIn(shown, [...groups, shown], fixed, work, slide, own)
    const before = own && id !== undefined ? work.known?.(id, shape, groups) : undefined
    if (before !== undefined) return [before]
    const drawn =
      shown.name === 'p:graphicFrame'
        ? frameOf(shown, groups, place, work)
        : drawShape({ shape: shown, groups, of: place }, work)
    return drawn === undefined
      ? []
      : [{ id, place, ...drawn, instructions: [...drawn.instructions, ...linkOver(shape, drawn.position, work)] }]
  })
}
const shows = (tree: Element | undefined): boolean =>
  tree?.attributes['showMasterSp'] !== '0' && tree?.attributes['showMasterSp'] !== 'false'

export function drawPage(
  deck: DeckReader,
  entry: SlideEntry,
  cache: ParagraphCache,
  known?: KnownShape,
): DrawnPage | undefined {
  const around = surroundings(deck, entry.path),
    number = deck.numberOf(entry.id)
  if (around === undefined || number === undefined) return undefined
  const notes = new Set<string>(),
    first = firstSlideNumber(deck),
    work: PageWork = {
      deck,
      around,
      palette: paletteOf(around),
      fonts: themeFonts(around.theme),
      cache,
      slideNumber: number - 1 + first,
      note: (text) => {
        notes.add(text)
      },
      known,
    }
  const frame: Frame = { x: 0, y: 0, ...deck.size },
    fill = slideBackground(around, work.palette).fill
  const background = [
    {
      kind: 'path',
      path: rectangle(0, 0, frame.width, frame.height),
      fill: { kind: 'solid', colour: '#FFFFFF' },
    } as const,
    ...filled(rectangle(0, 0, frame.width, frame.height), frame, fill, 0, paintingFor(work, '')),
  ]
  const from = (tree: Element | undefined): readonly PlacedShape[] => {
    const root = treeRoot(tree)
    return root === undefined ? [] : shapesIn(root, [], '', work, '', false)
  }
  const behind = shows(around.slide)
      ? [...(shows(around.layout) ? from(around.master) : []), ...from(around.layout)]
      : [],
    root = treeRoot(around.slide)
  return {
    background,
    behind,
    shapes: root === undefined ? [] : shapesIn(root, [], undefined, work, entry.id),
    notExact: [...notes],
  }
}
