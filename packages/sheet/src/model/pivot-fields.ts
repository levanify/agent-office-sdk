import type { ColumnKey } from './ids.ts'
import type { Pivot, PivotValue } from './sheet-parts.ts'

export const isWide = (pivot: Pick<Pivot, 'columns' | 'moreRows' | 'moreValues' | 'layout'>): boolean =>
  pivot.columns === undefined ||
  pivot.moreRows !== undefined ||
  pivot.moreValues !== undefined ||
  pivot.layout !== undefined
export const rowFieldsOf = ({ rows, moreRows = [] }: Pick<Pivot, 'rows' | 'moreRows'>): readonly ColumnKey[] => [
  rows,
  ...moreRows,
]
export const valuesOf = ({
  values,
  aggregate,
  valueName,
  moreValues = [],
}: Pick<Pivot, 'values' | 'aggregate' | 'valueName' | 'moreValues'>): readonly PivotValue[] => [
  { column: values, aggregate, ...(valueName === undefined ? {} : { name: valueName }) },
  ...moreValues,
]
export const nameOfValue = (value: PivotValue, title: (column: ColumnKey) => string | undefined): string =>
  value.name ?? `${value.aggregate} of ${title(value.column) ?? ''}`
export const headingRowsOf = (pivot: Pivot): number =>
  pivot.columns === undefined ? 1 : valuesOf(pivot).length === 1 ? 2 : 3
