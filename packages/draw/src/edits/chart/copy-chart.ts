import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { storedChart } from '../../charts/chart-files.ts'
import { chartReasons } from '../../charts/chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { Link, LinkId } from '../../model/margin.ts'
import { linksOf, newLinks } from '../../changing/chart-step.ts'
import { ChartAt } from '../../changing/chart-words.ts'
import { asNewChart } from './restore-chart.ts'

export const copyChart = defineEdit<HasCharts, WritesCharts>()({
  ...asNewChart, name: 'copyChart', refuses: chartReasons, says: 'Copies a chart with everything in it, also one that cannot be edited. Changing the copy never changes the original',
  input: z.strictObject({ chart: ChartAt, to: z.string().min(1).max(2_000).describe('Such as "Slide 4", or "Revenue!H20"'), name: z.string().min(1).max(200).optional(), x: z.number().optional(), y: z.number().optional(), width: z.number().min(20).max(5_000).optional(), height: z.number().min(20).max(5_000).optional() }),
  resolve: (file, input, context) => {
    const at = file.charts.find(input.chart)
    if (isRefusal(at)) return at
    const files = file.charts.files(at), old = file.charts.seatOf(at)
    if (files === undefined || old === undefined) return refuse('deleted', 'That chart is no longer there')
    const seat = file.charts.seat({ on: input.to, name: input.name ?? old.name, x: input.x ?? (file.kind === 'sheet' ? undefined : old.x), y: input.y ?? (file.kind === 'sheet' ? undefined : old.y), width: input.width ?? old.width, height: input.height ?? old.height }, context)
    if (isRefusal(seat)) return seat
    const links = linksOf(file, at).map((l) => Link.parse({ ...l, id: LinkId.parse(`l_${context.ids.next().replace(/[^0-9A-Za-z]/g, '')}`), at: seat.at }))
    return { seat, chart: storedChart(files), links: newLinks(links) }
  },
  example: { chart: 'Slide 1/Chart 1', to: 'Slide 2' },
})
