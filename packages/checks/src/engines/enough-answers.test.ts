import { describe, expect, it } from 'vitest'
import { datesAndBonds, waiting } from './enough-answers.data.ts'
import { ExcelAnswers, least, tooFew } from './enough-answers.ts'

const [listed = ''] = [...waiting.keys()], had = waiting.get(listed) ?? 0
describe('how many answers of Excel stand behind a function', () => {
  it('N22 names a function that has fewer answers than it needs and is not on the list', () => {
    expect(tooFew(['ANEWONE'], () => 11)).toEqual(['ANEWONE has 11 answers from Excel and needs 12'])
    expect(tooFew(['ANEWONE'], () => 12)).toEqual([])
    expect([...datesAndBonds].filter((name) => least(name) !== 60)).toEqual([])
  })
  it('N22 does not let a function on the list lose answers, or stay there with enough of them', () => {
    expect(tooFew([listed], () => had)).toEqual([])
    expect(tooFew([listed], () => had - 1)).toHaveLength(1)
    expect(tooFew([listed], () => 60)).toHaveLength(1)
  })
  it('N22 counts the same answer to the same formula once', () => {
    const answers = new ExcelAnswers()
    for (const [formula, result] of [['SUM(1,2)', '3'], ['SUM(1,2)', '3'], ['SUM(2,2)', '4']] as const) answers.add('SUM', formula, result)
    expect(answers.count('SUM')).toBe(2)
  })
})
