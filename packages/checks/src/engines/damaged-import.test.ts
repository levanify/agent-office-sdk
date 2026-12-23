import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'u_1',
      ids: { next: () => 'item' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const cases = [
  {
    ending: 'xlsx',
    made: () => {
      const file = workbooks.create('Plan', host())
      done(file.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[1]] }]))
      return done(file.exportOffice()).bytes
    },
    open: (bytes: Uint8Array) => workbooks.importOffice(bytes, 'Plan.xlsx', host()),
    path: 'xl/styles.xml',
    good: 'patternType="gray125"',
    bad: 'patternType="striped"',
  },
  {
    ending: 'pptx',
    made: () => {
      const file = decks.create('Plan', host())
      done(file.edit([{ edit: 'addSlide', layout: 'Blank', where: 'end' }]))
      return done(file.exportOffice()).bytes
    },
    open: (bytes: Uint8Array) => decks.importOffice(bytes, 'Plan.pptx', host()),
    path: 'ppt/presentation.xml',
    good: /<p:sldId id="\d+"/,
    bad: '<p:sldId id="first"',
  },
] as const
const saysWhy: unknown = expect.stringMatching(/could not read this file/)
const refusal = { refused: 'invalid', message: saysWhy }
function answerTo({ made, open, path, good, bad }: (typeof cases)[number]): unknown {
  const pack = OfficePackage.open(made()),
    text = pack.text(path) ?? ''
  expect(text).toMatch(good)
  pack.setBytes(path, new TextEncoder().encode(text.replace(good, bad)))
  return open(pack.save())
}
it('F04 refuses a damaged workbook with a value outside its format as an answer and never as an exception [cap:SH-73]', () => {
  expect(() => answerTo(cases[0])).not.toThrow()
  expect(answerTo(cases[0])).toMatchObject(refusal)
})
it('F04 refuses a damaged deck with a value outside its format as an answer and never as an exception [cap:SL-56]', () => {
  expect(() => answerTo(cases[1])).not.toThrow()
  expect(answerTo(cases[1])).toMatchObject(refusal)
})
