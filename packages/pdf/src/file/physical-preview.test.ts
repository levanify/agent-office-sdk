import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { physicalPage } from './physical-page.cases.ts'

it('L09 caches a preview fitted to the physical crop without reapplying UserUnit [cap:PD-02]', () => {
  const pdf = physicalPage(2), request = { page: 1, size: 80 }
  const preview = isRefusal(pdf) ? pdf : pdf.thumbnail(request)
  expect(preview).toMatchObject({ drawing: { width: 40, height: 80 }, matrix: [0, 0.8, 0.8, 0, -16, -8] })
  if (isRefusal(pdf) || isRefusal(preview)) throw new Error('Missing PDF preview')
  const repeated = pdf.thumbnail(request)
  expect(isRefusal(repeated) ? repeated : repeated.drawing).toBe(preview.drawing)
  expect(pdf.thumbnail({ page: 1, size: 40 })).toMatchObject({ drawing: { width: 20, height: 40 } })
})
