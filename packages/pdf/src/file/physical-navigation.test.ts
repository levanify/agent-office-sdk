import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { physicalPage } from './physical-page.cases.ts'

it('L09 maps raw destinations and pointer anchors through physical units and rotation [cap:PD-03]', () => {
  const pdf = physicalPage(2)
  const view = isRefusal(pdf) ? pdf : pdf.navigate({ page: 1, zoom: 2, position: { x: 20, y: 30 }, anchor: { x: 100, y: 50 } })
  expect(view).toMatchObject({ frame: { x: 60, y: 10, width: 200, height: 400 }, matrix: [0, 4, 4, 0, -20, -30] })
  if (isRefusal(view)) throw new Error(view.message)
  const [a, b, c, d, e, f] = view.inverse
  expect([100 * a + 50 * c + e, 100 * b + 50 * d + f]).toEqual([20, 30])
})
