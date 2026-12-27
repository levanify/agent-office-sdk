import { shownValue, type Cell, type Scalar } from '../model/cell.ts'
import { generalText } from '../values/reading.ts'

export const asText = (value: Scalar): string =>
  value === null
    ? ''
    : typeof value === 'number'
      ? generalText(value)
      : typeof value === 'boolean'
        ? value
          ? 'TRUE'
          : 'FALSE'
        : typeof value === 'object'
          ? value.error
          : value
export const headingText = (cell: Cell | undefined): string => asText(shownValue(cell))
