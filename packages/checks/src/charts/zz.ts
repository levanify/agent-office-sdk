import { officeCharts } from './office-charts.ts'
import { runOfficeChain } from './office-chains.ts'
const { charts, closed } = await officeCharts()
console.log(charts.length, closed, Object.entries(Object.groupBy(charts, (c) => c.where)).map(([k, v]) => [k, v?.length]))
let steps = 0, refused = 0
for (const [i, chart] of charts.entries()) { const t = Date.now(); let r; try { r = runOfficeChain(i + 1, 10, chart) } catch (e) { r = { steps: 0, refused: [], wrong: `THREW ${e instanceof Error ? e.stack?.slice(0, 500) : ''}` } } steps += r.steps; refused += r.refused.length; if (r.wrong !== undefined || Date.now() - t > 5000) console.log(`${i} ${chart.path.slice(-70)} ${chart.name} ${Date.now() - t}ms: ${r.wrong?.slice(0, 700)}`) }
console.log(steps, refused)
