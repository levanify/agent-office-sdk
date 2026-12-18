// node --no-warnings experiments/core-types/conflicts.mjs
// Two people change one model, and neither has seen what the other did. When must we ask?
// The answers were written down first, by what would be right in a finance team. The rule under test is `clash` in src/core.ts.
import { registerHooks } from 'node:module'
import { pathToFileURL } from 'node:url'
import { join } from 'node:path'
import { modules } from './compiler.mjs'
registerHooks({ resolve: (name, context, next) => name === 'zod' ? next(pathToFileURL(join(modules, 'zod/index.js')).href, context) : next(name, context) })
const { clash } = await import('./src/core.ts')

// A small model. Revenue lines add up to Revenue, costs to Costs, and both lead to Profit. A second table has its own unit.
const rows = ['label', 'head', 'emea', 'amer', 'blank1', 'blank2', 'revenue', 'cogs', 'opex', 'blank3', 'costs', 'profit', 'gap', 'label2', 'head2', 'staff', 'sites', 'people'], cols = ['a', 'fy25', 'fy26']
const numbers = new Set(['emea', 'amer', 'cogs', 'opex', 'staff', 'sites'].flatMap((r) => ['fy25', 'fy26'].map((c) => `${r}/${c}`)))
const sums = { revenue: ['emea', 'blank2'], costs: ['cogs', 'blank3'], people: ['staff', 'sites'] }          // each adds up a range directly. Profit is revenue minus costs, so it adds up no range
const tables = [{ from: 'head', to: 'profit', heads: 'head' }, { from: 'head2', to: 'people', heads: 'head2' }], names = { AllRevenue: ['emea', 'blank2'] }
const between = (from, to) => rows.slice(rows.indexOf(from), rows.indexOf(to) + 1), box = (from, to, of = cols) => new Set(between(from, to).flatMap((r) => of.map((c) => `${r}/${c}`)))
const tableOf = (row) => tables.find((t) => between(t.from, t.to).includes(row))
/** A place is a list of cells here. Two places overlap when they share one. A gap lies in a range when both its sides do. */
const places = new Map(), place = (name, cells) => { places.set(name, cells); return name }
const cell = (at) => place(at, new Set([at])), row = (r) => place(`row ${r}`, box(r, r)), range = (from, to, c) => place(`${c} ${from}:${to}`, box(from, to, [c]))
const overlap = (a, b) => { const there = places.get(b); return Array.isArray(a) ? a.every((r) => [...there].some((x) => x.startsWith(`${r}/`))) : [...places.get(a)].some((x) => there.has(x)) }

// What each edit touches. This is the part that the plan describes in words. `weak` leaves one part of it out, to see whether a situation notices.
let weak = ''
const totalsOver = (at) => { const [r, c] = at.split('/'); return Object.entries(sums).filter(([, [from, to]]) => between(from, to).includes(r)).map(([total]) => ({ joins: cell(`${total}/${c}`) })) }
const unit = /\bin (usd |eur )?(thousands|millions|billions)\b|%|\bbps\b/i, texts = { 'label/a': 'Revenue, $ in millions', 'label2/a': 'Headcount' }
/** A table reaches one row further than its last line, because that is where it grows. */
const reach = (t) => weak === 'a table ends at its last line' ? t.to : rows[rows.indexOf(t.to) + 1] ?? t.to
/** A label covers its table. If it stands in no table, or above one, nobody can tell, so it covers everything below it up to the next label. */
const coveredBy = (r) => { const own = tableOf(r), next = rows.findIndex((x, i) => i > rows.indexOf(r) && x.startsWith('label')); return own ? place(`table ${own.from}`, box(own.from, reach(own))) : place(`below ${r}`, box(r, rows[(next < 0 ? rows.length : next) - 1])) }
/** A formula counts as a number. Nobody can know before it is calculated whether it will give one. */
const counts = (value) => typeof value === 'number' || value?.formula !== undefined && weak !== 'a formula is no number'
const type = (at, value) => { const [r, c] = at.split('/'), is = counts(value), was = numbers.has(at), own = tableOf(r)
  return [{ writes: cell(at), what: 'content' }, ...(is ? [{ uses: cell(at), what: 'meaning' }] : []), ...(is !== was ? totalsOver(at) : []),
    ...(own?.heads === r ? [{ writes: range(own.from, reach(own), c), what: 'meaning' }] : []), ...([value, weak === 'only the new words of a label count' ? '' : texts[at]].some((x) => typeof x === 'string' && unit.test(x)) ? [{ writes: coveredBy(r), what: 'meaning' }] : [])] }
/** A new row is in nobody's table yet. So its numbers take their meaning from the cells above and below them, and join the totals that the gap lies in. */
const insert = (above, below, values = {}) => { const filled = Object.keys(values).filter((c) => counts(values[c]))
  const joined = Object.entries(sums).filter(([, [from, to]]) => [above, below].every((r) => between(from, to).includes(r))).flatMap(([total]) => filled.map((c) => ({ joins: cell(`${total}/${c}`) })))
  return [{ opens: [above, below] }, ...joined, ...(weak === 'a new row does not look at its neighbours' ? [] : filled.flatMap((c) => [above, below].map((r) => ({ uses: cell(`${r}/${c}`), what: 'meaning' }))))] }
/** A row that goes takes its words with it. If one of them was a unit or a heading, the numbers below it mean something else now. */
const remove = (r) => [{ writes: row(r), what: 'existence' }, ...cols.filter((c) => numbers.has(`${r}/${c}`)).flatMap((c) => totalsOver(`${r}/${c}`)),
  ...(weak === 'a deleted row takes no meaning with it' ? [] : cols.flatMap((c) => type(`${r}/${c}`, '')).filter((t) => t.what === 'meaning' && 'writes' in t))]
const look = (from, to, c) => [{ writes: range(from, to, c), what: 'format' }], numberFormat = (from, to, c) => [...look(from, to, c), { writes: range(from, to, c), what: 'meaning' }]
/** A formula is right for the numbers as its author saw them: which there are, and what they mean. */
const formula = (at, ...ranges) => [...type(at, { formula: ranges }), ...ranges.flatMap(([from, to, c]) => ['existence', ...(weak === 'a formula does not mind what its numbers mean' ? [] : ['meaning'])].map((what) => ({ uses: range(from, to, c), what })))]
const all = (...edits) => edits.flat()

const ask = true, fine = false
const situations = () => [
  ['Both type APAC, 100, into their own blank row inside one total', all(type('blank1/a', 'APAC'), type('blank1/fy26', 100)), all(type('blank2/a', 'APAC'), type('blank2/fy26', 100)), ask],
  ['Both insert a row with a number inside one total', insert('amer', 'blank1', { a: 'APAC', fy26: 100 }), insert('blank1', 'blank2', { a: 'APAC', fy26: 100 }), ask],
  ['One pastes three numbers into blank cells of a total, the other types one there', all(type('blank1/fy25', 1), type('blank1/fy26', 2)), type('blank2/fy26', 3), ask],
  ['One deletes a line of a total, the other adds one', remove('amer'), type('blank1/fy26', 100), ask],
  ['One clears a number in a total, the other adds one', type('amer/fy26', ''), type('blank1/fy26', 100), ask],
  ['Both insert an empty row in one place', insert('amer', 'blank1'), insert('amer', 'blank1'), fine],
  ['One adds a revenue line and the other a cost line. Both end up in profit', type('blank1/fy26', 100), type('blank3/fy26', 40), fine],
  ['They add lines to one total, in different years', type('blank1/fy25', 100), type('blank2/fy26', 100), fine],
  ['One adds a number to a blank row of a total, the other makes the total end above it', type('blank1/fy26', 100), formula('revenue/fy26', ['emea', 'amer', 'fy26']), ask],
  ['One adds a number to a total, the other types a number over the total', type('blank1/fy26', 100), type('revenue/fy26', 300), ask],
  ['One adds a number to a total, the other deletes the total', type('blank1/fy26', 100), remove('revenue'), ask],
  ['One adds a number to a total, the other rewrites the total and still includes that row', type('blank1/fy26', 100), formula('revenue/fy26', ['emea', 'blank2', 'fy26']), ask],
  ['One changes a number that was in the total already, the other rewrites the total', type('emea/fy26', 90), formula('revenue/fy26', ['emea', 'blank2', 'fy26']), fine],
  ['One adds a number to a total, the other changes the total of another year', type('blank1/fy26', 100), formula('revenue/fy25', ['emea', 'amer', 'fy25']), fine],
  ['They change two numbers that were there already', type('emea/fy26', 90), type('amer/fy26', 80), fine],
  ['They change the same number', type('emea/fy26', 90), type('emea/fy26', 91), ask],
  ['One types words in a blank row of a total, the other a number', type('blank1/a', 'To come'), type('blank2/fy26', 100), fine],
  ['The label above the table goes from millions to thousands, the other types a number', type('label/a', '$ in thousands'), type('blank1/fy26', 5), ask],
  ['That label, and a number in the table below with its own label', type('label/a', '$ in thousands'), type('staff/fy26', 12), fine],
  ['A new label inside a table, and a number far to the right of it', type('cogs/a', 'Cost of sales, in thousands'), type('opex/fy26', 12), ask],
  ['Both type numbers under the same unchanged label', type('emea/fy26', 5), type('cogs/fy26', 6), fine],
  ['The heading FY26 becomes FY27, the other types in that column', type('head/fy26', 'FY27'), type('emea/fy26', 5), ask],
  ['That heading, and a number in the next column', type('head/fy26', 'FY27'), type('emea/fy25', 5), fine],
  ['A column becomes percentages, the other types in it', numberFormat('emea', 'amer', 'fy26'), type('emea/fy26', 5), ask],
  ['A column becomes bold, the other types in it', look('emea', 'amer', 'fy26'), type('emea/fy26', 5), fine],
  ['Both give one cell another look', look('emea', 'emea', 'fy26'), look('emea', 'amer', 'fy26'), ask],
  ['One deletes a row, the other types in it', remove('amer'), type('amer/fy26', 5), ask],
  ['One deletes a row, the other writes a formula that uses it', remove('amer'), formula('gap/fy26', ['amer', 'amer', 'fy26']), ask],
  ['One adds up a range, the other inserts a row in the middle of it', formula('gap/fy26', ['emea', 'blank2', 'fy26']), insert('amer', 'blank1', { fy26: 7 }), ask],
  ['One adds up a range by its name, the other inserts a row in the middle of it', formula('gap/fy26', [...names.AllRevenue, 'fy26']), insert('amer', 'blank1', { fy26: 7 }), ask],
  ['One adds up a range, the other inserts a row somewhere else', formula('gap/fy26', ['emea', 'blank2', 'fy26']), insert('cogs', 'opex', { fy26: 7 }), fine],
  ['Two formulas over the same range', formula('gap/fy26', ['emea', 'blank2', 'fy26']), formula('gap/fy25', ['emea', 'blank2', 'fy26']), fine],
  ['Price and volume, which both lead to the same result', type('staff/fy26', 12), type('sites/fy26', 3), fine],
  ['The label goes from millions to thousands, the other inserts a row with a number', type('label/a', '$ in thousands'), insert('amer', 'blank1', { a: 'APAC', fy26: 5 }), ask],
  ['That label, and an empty row', type('label/a', '$ in thousands'), insert('amer', 'blank1'), fine],
  ['That label, and a row with a number right under the last line of the table', type('label/a', '$ in thousands'), insert('profit', 'gap', { fy26: 5 }), ask],
  ['A new label inside the table, and a number typed right under its last line', type('cogs/a', 'Cost of sales, in thousands'), type('gap/fy26', 5), ask],
  ['The heading FY26 becomes FY27, the other inserts a row with a number in that column', type('head/fy26', 'FY27'), insert('amer', 'blank1', { fy26: 5 }), ask],
  ['That heading, and a row with a number only in the next column', type('head/fy26', 'FY27'), insert('amer', 'blank1', { fy25: 5 }), fine],
  ['A column becomes percentages, the other inserts a row with a number in it', numberFormat('emea', 'blank2', 'fy26'), insert('amer', 'blank1', { fy26: 5 }), ask],
  ['A column becomes bold, the other inserts a row with a number in it', look('emea', 'blank2', 'fy26'), insert('amer', 'blank1', { fy26: 5 }), fine],
  ['The label is cleared, the other types a number', type('label/a', ''), type('emea/fy26', 5), ask],
  ['Both write a formula into their own blank row inside one total', formula('blank1/fy26', ['staff', 'staff', 'fy26']), formula('blank2/fy26', ['sites', 'sites', 'fy26']), ask],
  ['One writes a formula into a blank row of a total, the other types a number in another', formula('blank1/fy26', ['staff', 'staff', 'fy26']), type('blank2/fy26', 100), ask],
  ['Both insert a row with a formula inside one total', insert('amer', 'blank1', { fy26: { formula: [] } }), insert('blank1', 'blank2', { fy26: { formula: [] } }), ask],
  ['A formula takes the place of a number, the other adds a line to the same total', formula('amer/fy26', ['staff', 'staff', 'fy26']), type('blank1/fy26', 100), fine],
  ['The label goes from millions to thousands, the other writes a formula over the table', type('label/a', '$ in thousands'), formula('people/fy25', ['emea', 'amer', 'fy26']), ask],
  ['The row with the unit label is deleted, the other types a number in the table below it', remove('label'), type('emea/fy26', 5), ask],
  ['The row with the headings is deleted, the other types a number under one of them', remove('head'), type('emea/fy26', 5), ask],
  ['The row of another table\'s label is deleted, the other types a number in the first table', remove('label2'), type('emea/fy26', 5), fine],
  ['The label loses its unit and keeps its words, the other types a number', type('label/a', 'Revenue'), type('emea/fy26', 5), ask],
]
const asks = (a, b) => a.some((x) => b.some((y) => clash(x, y, overlap)))
let problems = 0
for (const [name, a, b, expected] of situations()) {
  const says = asks(a, b), other = asks(b, a)
  if (says !== expected || other !== expected) problems++
  console.log(`  ${says === expected && other === expected ? 'passes ' : 'PROBLEM'}  ${expected ? 'ask ' : 'fine'}  ${name}${says === other ? '' : ', and the answer depends on who was first'}`)
}
console.log('\nWeaker rules. The first two are what an earlier plan had, and the others are what a reviewer found in the last one.')
const inserted = (t) => t.some((x) => 'opens' in x)
const weaker = { 'only an inserted number joins a total': (a, b) => { const keep = (t) => t.filter((x) => !('joins' in x) || inserted(t)); return asks(keep(a), keep(b)) },
  'two people who type under one heading clash': (a, b) => asks(a, b) || a.some((x) => b.some((y) => 'uses' in x && 'uses' in y && x.what === 'meaning' && y.what === 'meaning' && x.uses.split('/')[1] === y.uses.split('/')[1])),
  'a new row does not look at its neighbours': asks, 'only the new words of a label count': asks, 'a table ends at its last line': asks, 'a formula is no number': asks, 'a formula does not mind what its numbers mean': asks, 'a deleted row takes no meaning with it': asks }
for (const [rule, answer] of Object.entries(weaker)) { weak = rule; const wrong = situations().filter(([, a, b, expected]) => answer(a, b) !== expected).length; if (wrong === 0) problems++; console.log(`  ${wrong ? 'noticed' : 'PROBLEM'}  ${rule}: ${wrong} wrong`) }
console.log(`\n${situations().length} situations and ${Object.keys(weaker).length} weaker rules, ${problems} problems`)
process.exitCode = problems ? 1 : 0
