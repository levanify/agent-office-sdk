import { expect, it } from 'vitest'
import { bytesOfText } from '../xml/encoding.ts'
import { NotAnOfficeFile } from '../xml/damage.ts'
import { OfficePackage } from './office-package.ts'

it('F09 gives a new part a name that no other part has, also when only its capital letters differ', () => {
  const parts = new Map(
    ['xl/worksheets/Sheet1.xml', 'xl/worksheets/sheet2.xml'].map((path) => [path, bytesOfText('<worksheet/>')]),
  )
  expect(new OfficePackage(parts).freePath('xl/worksheets/sheet#.xml')).toBe('xl/worksheets/sheet3.xml')
})

it('F09 refuses a file with two parts under one name, also when only their capital letters differ', () => {
  const whole = new Map(['[Content_Types].xml', 'xl/worksheets/sheet1.xml'].map((path) => [path, bytesOfText('<x/>')])),
    twice = new Map([...whole, ['xl/worksheets/Sheet1.xml', bytesOfText('<y/>')]])
  expect(OfficePackage.open(new OfficePackage(whole).save()).paths).toHaveLength(2)
  expect(() => OfficePackage.open(new OfficePackage(twice).save())).toThrow(NotAnOfficeFile)
})
