import { defineInverse, undoWith, type Inverse } from '@office/core'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { ChartStep, applyStep, checkStep, stepTouches } from '../../changing/chart-step.ts'

export const putChartBack: Inverse<HasCharts, WritesCharts, 'putChartBack', ChartStep> = defineInverse<HasCharts, WritesCharts>()({
  name: 'putChartBack', version: 1, stored: ChartStep, refuses: ['deleted', 'not_editable'], check: checkStep, touches: stepTouches,
  apply: (file, step) => undoWith(putChartBack, applyStep(file, step)),
})
export const asStep = {
  version: 1, role: 'editor', stored: ChartStep, check: checkStep, touches: stepTouches,
  apply: (file: WritesCharts, step: ChartStep) => undoWith(putChartBack, applyStep(file, step)),
} as const
