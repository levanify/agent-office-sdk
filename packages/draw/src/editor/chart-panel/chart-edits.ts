import type { RawEdit } from '@office/core'

type To = Readonly<Record<string, unknown>>
export const setChartData = (chart: string, data: unknown): RawEdit => ({ edit: 'setChartData', chart, data })
export const addSeries = (chart: string, what: To): RawEdit => ({ edit: 'addSeries', chart, ...what })
export const removeSeries = (chart: string, series: number): RawEdit => ({ edit: 'removeSeries', chart, series })
export const moveSeries = (chart: string, ...[series, to]: [number, number] | ['all', 'reverse']): RawEdit => ({ edit: 'moveSeries', chart, series, to })
export const setSeries = (chart: string, series: number | 'all', to: To): RawEdit => ({ edit: 'setSeries', chart, series, ...to })
export const setAxis = (chart: string, axis: string, to: To): RawEdit => ({ edit: 'setAxis', chart, axis, ...to })
export const setFinanceParts = (chart: string, to: To): RawEdit => ({ edit: 'setFinanceParts', chart, ...to })
export const setChartText = (chart: string, to: To): RawEdit => ({ edit: 'setChartText', chart, ...to })
export const setChartStyle = (chart: string, to: To): RawEdit => ({ edit: 'setChartStyle', chart, ...to })
