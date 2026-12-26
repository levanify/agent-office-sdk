import type { Scalar } from '../model/cell.ts'
import type { Block } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'

export interface Partner {
  readonly look: (node: CellNode) => void
  readonly tell: (value: Scalar) => void
  readonly offered: (node: CellNode) => Block | undefined
}
