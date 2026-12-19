import { officeCharts } from '../src/charts/office-charts.ts'
import { runHalfFromOffice } from '../src/charts/office-chains.ts'

// node packages/checks/run/chart-chains.mjs [COUNT] [FIRST]
// Chains of up to 30 edits. Every second one starts from a chart that Office made, out of the public files in reference/. Every step is saved and opened again.
const [count = '10000', first = '1'] = process.argv.slice(2), { charts } = await officeCharts(), from = Number(first), told = { steps: 0, office: 0, refused: 0, wrong: 0 }
if (charts.length === 0) throw new Error('There are no files of Office in reference/')
for (let seed = from; seed < from + Number(count); seed++) {
  const { start, ran } = runHalfFromOffice(seed, charts)
  told.steps += ran.steps
  told.refused += ran.refused.length
  if (start !== 'ours') told.office++
  if (ran.wrong !== undefined) { told.wrong++; if (told.wrong <= 20) console.log(`PROBLEM  chain ${seed} from ${start}: ${ran.wrong}`) }
  if ((seed - from + 1) % 100 === 0) console.log(`${seed - from + 1} of ${count}, ${told.wrong} wrong`)
}
console.log(`chains ${first} to ${from + Number(count) - 1}: ${told.office} of them from ${charts.length} charts that Office made, ${told.steps} steps, ${told.refused} refused, ${told.wrong} wrong`)
process.exitCode = told.wrong === 0 ? 0 : 1
