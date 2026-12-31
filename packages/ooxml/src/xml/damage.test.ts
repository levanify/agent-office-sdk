import { Result } from 'effect'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../package/office-package.ts'
import { attempt } from './attempt.ts'
import { BrokenXml, damageInWords, NotAnOfficeFile, reading } from './damage.ts'
import { bytesOfText, packFiles } from './encoding.ts'
import { readXml, xmlFrom } from './read.ts'
import { checkWhole } from './whole.ts'

const told = (result: Result.Result<unknown, { readonly message: string }>): string =>
  Result.isSuccess(result) ? 'read' : result.failure.message
const outside = 'There is text outside the root',
  early = 'The file ends too early'
const texts: readonly { readonly text: string; readonly whole: string; readonly inPieces?: string }[] = [
  { text: '<a>&#0;</a>', whole: '&#0; means nothing' },
  { text: '<a>< b/></a>', whole: 'A name is missing in a tag' },
  { text: '<a', whole: 'The file ends inside a tag' },
  { text: '<c r s="1"/>', whole: 'The attribute r has no value' },
  { text: '<c r=1/>', whole: 'The attribute r has no quotes' },
  { text: '<c r="1/>', whole: 'The attribute r never ends' },
  { text: '<c r="A1"s="2"/>', whole: 'The attribute s stands where it cannot stand' },
  {
    text: '<c r="A1" r="B7"/>',
    whole: 'The attribute r stands where it cannot stand',
    inPieces: 'The attribute r stands twice in one tag',
  },
  { text: '<a/>more', whole: outside },
  { text: '<a/><![CDATA[more]]>', whole: outside },
  { text: '<a><![CDATA[more', whole: 'A block of text never ends', inPieces: early },
  { text: '<!DOCTYPE a><a/>', whole: 'A file with its own definitions is not accepted' },
  { text: '<a></b>', whole: '</b> closes something that is not open' },
  { text: '<a/><b/>', whole: 'The file has two roots' },
  { text: '<a>'.repeat(1_002), whole: 'This file is nested deeper than any program writes' },
  { text: '<a>', whole: early },
  { text: '<!-- x', whole: early },
]
describe('what is said of a damaged file', () => {
  it.each(texts)('F08 says what is wrong with $text', ({ text, whole, inPieces = whole }) => {
    expect(told(xmlFrom(text))).toBe(whole)
    expect(told(attempt(() => checkWhole(text), BrokenXml))).toBe(inPieces)
    expect(() => readXml(text)).toThrow(BrokenXml)
  })
  it.each([
    ['hello', 'This is not an Office file'],
    ['PK but not a package', 'This file is damaged and cannot be unpacked'],
  ])('F08 says why %j is no Office file', (text, message) => {
    expect(told(OfficePackage.from(bytesOfText(text)))).toBe(message)
    expect(() => OfficePackage.open(bytesOfText(text))).toThrow(new NotAnOfficeFile({ message }))
  })
  it('F08 says what is wrong with a package', () => {
    const part = (path: string) => ({ path, bytes: bytesOfText('x'), squeeze: false })
    expect(told(OfficePackage.from(Uint8Array.of(0xd0, 0xcf)))).toBe(
      'This is an old or a locked Office file. Save it as a current one without a password',
    )
    expect(told(OfficePackage.from(packFiles([part('a')])))).toBe('This is not an Office file')
    expect(told(OfficePackage.from(packFiles([part('a'), part('A')])))).toBe(
      'This file is damaged. It has two parts with the name A',
    )
  })
  it('F08 gives damage as a result, names the file when its XML is broken, and lets a mistake of our own pass', () => {
    const words = (work: () => unknown): string =>
      Result.match(reading(work), {
        onSuccess: () => 'read',
        onFailure: (problem) => damageInWords(problem, 'Q3.xlsx'),
      })
    expect(words(() => readXml('<a>'))).toBe(`Q3.xlsx is damaged, so we cannot read it. ${early}`)
    expect(words(() => OfficePackage.open(bytesOfText('hello')))).toBe('This is not an Office file')
    expect(words(() => readXml('<a/>'))).toBe('read')
    expect(() => words(() => Reflect.apply(readXml, undefined, [undefined]))).toThrow(TypeError)
  })
})
