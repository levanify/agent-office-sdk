import { expect, it } from 'vitest'
import { excelCounts } from '../calculator/excel-counts.data.ts'
import { functionHelp } from './function-help.data.ts'

const help = new Map<string, readonly [string, string]>(Object.entries(functionHelp))

it('N05 calls no value of a function optional that Excel asks for [cap:EDITOR-FORMULAS]', () => {
  const wrong = [...excelCounts].flatMap(([name, { least = 0, also = least }]) => {
    const parts = (help.get(name)?.[0] ?? '').split(', '),
      needed = parts.filter((part) => part !== '...' && !/[[\]]/.test(part)).length
    return needed < Math.min(least, also) ? [name] : []
  })
  expect(wrong).toEqual([])
})
