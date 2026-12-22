import type { RawEdit } from '@office/core'
import type { TableReader, Row } from '../model/records.ts'
export interface ProjectionEditor {
  readonly planner: (
    command: 'freezeBaseline' | 'setDependencies' | 'moveRecord' | 'collapseRecord',
  ) => ProjectionEditor['write']
  readonly revision: number
  readonly write: ((edits: readonly RawEdit[], revision: number, title: string) => string | undefined) | undefined
}
export interface Projection extends ProjectionEditor {
  readonly table: TableReader
  readonly columns: readonly string[]
  readonly busy: boolean
  readonly choose: (row: Row) => void
  readonly close: () => void
}
