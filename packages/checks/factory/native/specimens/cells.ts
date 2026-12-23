import type { WorkbookEdit } from '@office/sheet'

type SetCells = Extract<WorkbookEdit, { readonly edit: 'setCells' }>
export const cells = (at: string, values: SetCells['values']): SetCells => ({ edit: 'setCells', at, values })
export const yellow = '#FFEB9C',
  white = '#FFFFFF'
