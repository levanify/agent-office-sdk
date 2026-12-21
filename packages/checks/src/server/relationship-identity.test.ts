import { expect, it } from 'vitest'
import { comparableParts } from './task-states.ts'

const letters = 'rspfhnbxguqqtj'
const digits = 'rh21px47gup1'
const other = 'r8aaax1234'
function paper(id: string, last = id, alternate = other, text = 'r12345"', swap = false) {
  const link = (key: string, name: string) => `<Relationship Id="${key}" Type="footer" Target="${name}.xml"/>`
  const refs = [id, last].map((key) => `<w:footerReference w:type="default" r:id="${key}"/>`).join('')
  return comparableParts(
    new Map([
      ['word/document.xml', `<w:document>${refs}<w:t>${text}</w:t></w:document>`],
      [
        'word/_rels/document.xml.rels',
        `<Relationships>${link(id, swap ? 'even' : 'default')}${link(alternate, swap ? 'default' : 'even')}</Relationships>`,
      ],
    ]),
  )
}

it('C09 compares generated Word references by binding and keeps quoted content [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', () => {
  const sample = paper(letters)
  expect(sample).toEqual(paper(digits))
  expect(sample).not.toEqual(paper(digits, other))
  expect(sample).not.toEqual(paper(digits, 'r01234'))
  expect(sample).not.toEqual(paper(digits, digits, other, 'r12345"', true))
  expect(sample).not.toEqual(paper(digits, digits, other, 'r67890"'))
  expect(() => paper(digits, digits, digits)).toThrow()
})
