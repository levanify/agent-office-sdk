import type { ChartTarget, Instruction } from '@office/draw'
import type { Element } from '@office/ooxml'
import type { ShapeId } from '../model/ids.ts'
import type { ShapePosition } from '../model/position.ts'
import type { DrawnCell } from './draw-table.ts'
import type { LaidText } from './shape-text.ts'

export interface PlacedShape { readonly id: ShapeId | undefined; readonly place: string; readonly position: ShapePosition; readonly instructions: readonly Instruction[]; readonly text?: LaidText | undefined; readonly targets?: readonly ChartTarget[]; readonly cells?: readonly DrawnCell[] | undefined }
export type KnownShape = (id: ShapeId, shape: Element, groups: readonly Element[]) => PlacedShape | undefined
