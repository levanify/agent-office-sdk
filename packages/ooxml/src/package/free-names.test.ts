import { expect, it } from 'vitest'
import { bytesOfText } from '../xml/encoding.ts'
import { OfficePackage } from './office-package.ts'

it('F09 gives a new part a name that no other part has, also when only its capital letters differ', () => {
  const parts = new Map(['xl/worksheets/Sheet1.xml', 'xl/worksheets/sheet2.xml'].map((path) => [path, bytesOfText('<worksheet/>')]))
  expect(new OfficePackage(parts).freePath('xl/worksheets/sheet#.xml')).toBe('xl/worksheets/sheet3.xml')
})
