// What the test models do not contain, checked against Microsoft's documentation and answers worked out by hand.
import assert from 'node:assert/strict'
import { build, MISSING } from './calc.mjs'

const at = (ref) => ({ r: Number(ref.slice(1)) - 1, c: ref.charCodeAt(0) - 65 })
/** The formula stands in Z51, unless it must be somewhere else. */
function open(formula, cells, saved = 0, place = 'Z51') {
  const typed = Object.entries(cells).map(([ref, v]) => ({ ...at(ref), v }))
  const book = build({ sheets: [{ name: 'S', cells: [...typed, { ...at(place), v: saved, f: { text: formula } }] }], names: [] }), ids = new Map(Object.keys(cells).map((ref, i) => [ref, i + 1]))
  book.recalc()
  const result = () => book.val.at(-1)?.code ?? book.val.at(-1)
  return { book, result, again: () => { book.recalc('now'); return result() }, type: (changes) => { for (const [ref, v] of Object.entries(changes)) book.val[ids.get(ref)] = v; book.recalc('now'); return result() } }
}
const evaluate = (...all) => open(...all).result()

// 64 levels, which is the most Excel allows.
let deep = '"none"'
for (let i = 64; i >= 1; i--) deep = `IF(A1=${i},"level ${i}",${deep})`
for (const i of [1, 2, 33, 63, 64]) assert.equal(evaluate(deep, { A1: i }), `level ${i}`)
assert.equal(evaluate(deep, { A1: 99 }), 'none')

const banded = 'IF(ISERROR(A1/B1),"n/a",IF(A1/B1>0.5,"high",IF(A1/B1>0.2,"mid",IF(A1/B1>=0,"low","negative"))))'
assert.equal(evaluate(banded, { A1: 1, B1: 0 }), 'n/a')
assert.equal(evaluate(banded, { A1: 3, B1: 4 }), 'high')
assert.equal(evaluate(banded, { A1: 1, B1: 4 }), 'mid')
assert.equal(evaluate(banded, { A1: 1, B1: 10 }), 'low')
assert.equal(evaluate(banded, { A1: -1, B1: 4 }), 'negative')
console.log('nested IF: 11 checks passed')

// Mistakes that a million matching cells did not show. Two reviewers found them.
const code = evaluate
assert.equal(code('SUMIFS(A1:A1,B1:B2,1)', { A1: 5, A2: 42, B1: 1, B2: 1 }), '#VALUE!')     // ranges of different shapes
assert.equal(code('SUMIFS(A1:A2,B1:B2,1)', { A1: 5, A2: 42, B1: 1, B2: 1 }), 47)
assert.equal(code('OFFSET(A1048576,1,0)', {}), '#REF!')                                     // below the last row
assert.equal(code('INDEX({1,2;3,4},1,3)', {}), '#REF!')                                     // outside a list
assert.equal(code('INDEX({1,2;3,4},2,2)', {}), 4)
assert.equal(code('2*_xll.PRICE(A1)', { A1: 1 }, 100), 100)                                 // the saved answer is for the whole cell
assert.equal(code('IF(A1=1,7,_xll.PRICE(A1))', { A1: 1 }, 100), 7)                          // the add-in is not needed here
assert.equal(code('IFERROR(_xll.PRICE(A1),0)', { A1: 1 }, 100), 100)                        // unknown is not an error
assert.equal(code('SUM(INDEX({1,2;3,4},0,2))', {}), 6)                                       // a zero means the whole column
assert.equal(code('SUM(INDEX({1,2;3,4},2,0))', {}), 7)                                       // or the whole row
assert.equal(code('SUM(INDEX({1,2;3,4},2))', {}), 7)
assert.equal(code('INDEX({1,2;3,4},-1,1)', {}), '#VALUE!')
console.log('other rules: 12 checks passed')

// The size of a range is what is written, however much of the sheet is in use.
for (const far of [{}, { D3: 999 }, { D9: 1 }]) {
  assert.equal(evaluate('SUMPRODUCT(A1:A2,B1:B3)', { A1: 2, B1: 3, ...far }, 0, 'C1'), '#VALUE!')
  assert.equal(evaluate('SUMPRODUCT(A1:A4,B2:B5)', { A1: 2, B2: 3, ...far }, 0, 'C1'), 6)
  assert.equal(evaluate('SUMPRODUCT((A1:A4+1)*(B2:B5+1))', { A1: 2, B2: 3, ...far }, 0, 'C4'), 15)
}
assert.equal(code('COUNT(TRUE,"5")', {}), 2)                                                 // written in the formula
assert.equal(code('COUNT(TRUE,"five")', {}), 1)
assert.equal(code('COUNT(A1:A2)', { A1: true, A2: '5' }), 0)                                 // the same inside a range
console.log('sizes and counting: 12 checks passed')

// A saved add-in answer belongs to what the formula read then. With anything else it is missing, and so is what uses it.
const chosen = open('IF(A1,7,_xll.PRICE(B1))', { A1: 2, B1: 5 }, 7)
assert.equal(chosen.result(), 7)
assert.equal(chosen.type({ A1: 0 }), MISSING)                                                // 7 was the other branch, not a price
assert.equal(chosen.type({ A1: 2 }), 7)
const price = open('_xll.PRICE(A1)+B1', { A1: 1, B1: 5, C1: 3 }, 105)
assert.equal(price.result(), 105)
assert.equal(price.type({ C1: 4 }), 105)                                                     // it does not read C1
assert.equal(price.type({ B1: 6 }), MISSING)                                                 // 105 had the old B1 in it
assert.equal(price.type({ B1: 5 }), 105)
assert.equal(price.type({ A1: 2 }), MISSING)
const hidden = open('IFERROR(_xll.PRICE(A1),0)', { A1: 1 }, 100)
assert.equal(hidden.type({ A1: 2 }), MISSING)                                                // a missing price is not zero
const moved = open('_xll.PRICE(OFFSET(A1,1,0))', { A1: 1, A2: 2 }, 100)
assert.equal(moved.result(), 100)
assert.equal(moved.type({ A2: 3 }), MISSING)
/** Several formulas in column Y, each with what Excel saved for it, or null if it saved nothing. Gives back what each of them shows. */
function chain(formulas, cells) {
  const typed = Object.entries(cells).map(([ref, v]) => ({ ...at(ref), v })), book = build({ sheets: [{ name: 'S', cells: [...typed, ...formulas.map(([text, v], i) => ({ r: i, c: 24, v, f: { text } }))] }], names: [] })
  const show = () => book.val.slice(-formulas.length).map((v) => v?.code ?? v); book.recalc()
  return { show, type: (v) => { book.val[1] = v; book.recalc('now'); return show() } }
}
const uses = ['Y1', 'SUM(Y1)', 'COUNT(Y1)', 'IFERROR(Y1,0)', 'Y1&""', 'SUMPRODUCT(Y1:Y1,Y1:Y1)', 'IF(Y1>0,1,2)']
const never = chain([['_xll.PRICE(A1)', null], ...uses.map((f) => [f, null])], { A1: 1 })
assert.deepEqual(never.show(), Array(8).fill(MISSING))                                       // Excel saved no price, so no total has one either
const once = chain([['_xll.PRICE(A1)', 100], ['Y1', 100], ['SUM(Y1)', 100], ['A1+1', 2]], { A1: 1 })
assert.deepEqual(once.show(), [100, 100, 100, 2])
assert.deepEqual(once.type(2), [MISSING, MISSING, MISSING, 3])                               // and what does not use it goes on
assert.deepEqual(once.type(1), [100, 100, 100, 2])
assert.deepEqual(chain([['_xll.PRICE(A1)', ''], ['Y1&"x"', 'x']], { A1: 1 }).show(), ['', 'x'])  // an empty text that Excel saved is an answer
const Failed = open('1/0', {}).book.val.at(-1).constructor, spelled = open('_xll.PRICE(A1)', { A1: new Failed('#N/A') }, 100)
assert.equal(spelled.result(), 100); assert.equal(spelled.type({ A1: '#N/A' }), MISSING)      // the error #N/A, and a text that looks like it
assert.deepEqual(chain([['ISERROR("#N/A")', false], ['ISERROR(#N/A)', true]], {}).show(), [false, true])   // the same difference, written in a formula
console.log('saved add-in answers: 19 checks passed')

// A formula that uses itself goes on from its last result.
const loop = open('Z51/2+1', {}, 2)
assert.deepEqual([loop.result(), loop.again(), loop.again()], [2, 2, 2])
const restless = open('Z51/2+1', {}, 0)
assert.deepEqual([restless.result(), restless.again(), restless.again()], [1, 1.5, 1.75])
console.log('loops: 2 checks passed')
