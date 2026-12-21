import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { physicalPage } from './physical-page.cases.ts'

it('L09 reports adjacent run glyphs in physical points of a rotated PDF crop [cap:PD-04]', () => {
  const pdf = physicalPage(2, true)
  expect(isRefusal(pdf) ? pdf : pdf.search({ query: 'ab' })).toEqual([{
    id: '3 0 R', page: 1, text: 'AB',
    quads: [[56, 40, 56, 52, 36, 52, 36, 40], [56, 52, 56, 62, 36, 62, 36, 52]],
  }])
})
