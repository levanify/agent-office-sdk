import { expect, it } from 'vitest'
import { codeDocument, reopenedCode } from './word-code.ts'
it('W01 W08 preserves both literal source paragraphs and token colours across DOCX export and import [cap:DO-10]', () => {
  const { before, bytes } = codeDocument()
  const text = '{\n\t"rate": 3,  \n\n  "paid": true\n}  '
  const fonts = ['Liberation Mono']
  const expected = [
    { paragraph: 1, text, colours: ['#8EC9FF', '#CBB5FF', '#FFB885'], fonts },
    { paragraph: 2, text, colours: ['#20262D', '#20262D', '#20262D'], fonts },
  ]
  expect(before).toEqual(expected)
  expect(reopenedCode(bytes)).toEqual(expected)
})
