import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { physicalPage } from './physical-page.cases.ts'

it('L09 draws physical PDF units once and clips regions in displayed points [cap:PD-01]', () => {
  const pdf = physicalPage(2)
  expect(isRefusal(pdf) ? pdf : pdf.render({ page: 1 })).toMatchObject({ drawing: { width: 100, height: 200 }, matrix: [0, 2, 2, 0, -40, -20] })
  if (isRefusal(pdf)) throw new Error(pdf.message)
  expect(pdf.render({ page: 1, scale: 0.5, region: { x: 4, y: 8, width: 90, height: 120 } })).toMatchObject({ drawing: { width: 45, height: 60 }, matrix: [0, 1, 1, 0, -22, -14] })
  expect(pdf.render({ page: 2 })).toMatchObject({ drawing: { width: 200, height: 100 } })
  expect(physicalPage(0)).toHaveProperty('refused', 'invalid')
})
