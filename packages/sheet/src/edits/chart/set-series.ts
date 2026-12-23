import { defineEdit } from '@office/core'
import { seriesChange, type HasCharts, type WritesCharts } from '@office/draw'
import { SheetSeriesInput } from '../../changing/chart-edits.ts'

export const setSeries = defineEdit<HasCharts, WritesCharts>()({
  name: 'setSeries',
  ...seriesChange,
  input: SheetSeriesInput,
  example: {
    chart: 'Revenue!Chart 1',
    series: 'Margin',
    errors: { plusRange: 'Revenue!B2:B6', minusRange: 'Revenue!C2:C6' },
  },
})
