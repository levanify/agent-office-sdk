import { expect, it } from 'vitest'
import { functionNames } from '../calculator/function-list.ts'
import { callAt, helpOf, suggestionsAt, wordsIn } from './formula-words.ts'
import { functionHelp } from './function-help.data.ts'

it('N05 keeps the picker in sync with installed calculations [cap:EDITOR-FORMULAS]', () => {
  const names = functionNames()
  expect(names.filter((name) => helpOf(name) === undefined)).toEqual([])
  expect(Object.keys(functionHelp).sort()).toEqual(names.toSorted())
  for (const name of names) {
    const help = helpOf(name.toLowerCase())
    expect(help?.name).toBe(name)
    expect(help?.says.trim()).toBeTruthy()
    const text = '=' + name.toLowerCase() + '('
    expect(callAt(wordsIn(text), text.length)?.help, name).toEqual(help)
  }
})

it('N05 offers argument hints for selections, references and generated arrays [cap:EDITOR-FORMULAS]', () => {
  const examples = [
    ['MAKEARRAY', 'rows, columns, lambda'], ['SCAN', 'initial_value, array, lambda'],
    ['AREAS', 'reference'], ['FORMULATEXT', 'reference'], ['GETPIVOTDATA', 'data_field, pivot_table, [field1, item1], ...'],
    ['CHOOSECOLS', 'array, col_num1, [col_num2], ...'], ['CHOOSEROWS', 'array, row_num1, [row_num2], ...'],
    ['WRAPCOLS', 'vector, wrap_count, [pad_with]'], ['WRAPROWS', 'vector, wrap_count, [pad_with]'],
    ['EXPAND', 'array, rows, [columns], [pad_with]'], ['RANDARRAY', '[rows], [columns], [min], [max], [whole_number]'],
  ] as const
  for (const [name, inputs] of examples) {
    const prefix = '=' + name.toLowerCase()
    expect(suggestionsAt(wordsIn(prefix), prefix.length, [])?.list[0]?.text, name).toBe(name)
    expect(helpOf(name)?.inputs, name).toEqual(inputs.split(', '))
  }
  expect(helpOf('NO_SUCH_FORMULA')).toBeUndefined()
})
