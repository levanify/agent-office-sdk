import type { Instruction } from '@office/draw'
import { child, childrenOf, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'
import { done, fonts, host } from './section-widths.cases.ts'

const flat = (items: readonly Instruction[]): readonly Instruction[] =>
  items.flatMap((i) => ('inside' in i ? flat(i.inside) : [i]))
function report() {
  const file = documents.create('Automatic breaks', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'hyphenation' }] },
      {
        edit: 'setSection',
        section: 'all',
        paper: { width: 180, height: 300 },
        margins: { left: 70, right: 70, top: 36, bottom: 36 },
      },
    ]),
  )
  return file
}
function visible(file: ReturnType<typeof report>) {
  return flat(done(file.pages(fonts)).page(0)?.instructions ?? [])
    .flatMap((i) => (i.kind === 'glyphs' ? [i.text] : []))
    .join('')
}
const policy = { language: 'en-US' as const, zone: 5.25, exceptions: ['hyp-henation'] }
const enable = { edit: 'setSection' as const, section: 'all', hyphenation: policy }
it('W01 W04 reflows Word pages with language and exception settings and reopens the same spelling [cap:DO-26]', () => {
  const file = report()
  expect(visible(file)).toBe('hyphenation')
  const result = file.edit([enable])
  expect(result).not.toHaveProperty('refused')
  expect(visible(file)).toBe('hyp-henation')
  const bytes = done(file.exportOffice()).bytes
  const settings = OfficePackage.open(bytes).xml('word/settings.xml')
  expect(child(settings, 'w:autoHyphenation')).toBeDefined()
  expect(child(settings, 'w:hyphenationZone')?.attributes['w:val']).toBe('105')
  const variables = childrenOf(child(settings, 'w:docVars'), 'w:docVar')
  expect(variables.find((e) => e.attributes['w:name'] === 'AgentOfficeHyphenation')?.attributes['w:val']).toContain(
    'hyp-henation',
  )
  const copy = done(documents.importOffice(bytes, 'Breaks.docx', host))
  expect(visible(copy)).toBe('hyp-henation')
  expect(done(copy.read({ what: 'content', place: 'paragraph 1' })).text?.[0]?.text).toBe('hyphenation')
  expect(copy.edit([{ ...enable, section: 'section 1' }])).toHaveProperty('refused', 'invalid')
  for (const exceptions of [
    ['A-bcde'],
    ['ab-cd'],
    ['ab--cde'],
    ['abcde', 'AB-CDE'],
    ['AB23cde'],
    Array.from({ length: 129 }, () => 'abcdz'),
  ]) {
    expect(copy.edit([{ ...enable, hyphenation: { ...policy, exceptions } }])).toHaveProperty('refused', 'invalid')
  }
  expect(visible(copy)).toBe('hyp-henation')
  done(copy.edit([{ ...enable, hyphenation: null }]))
  expect(visible(copy)).toBe('hyphenation')
  expect(visible(done(documents.importOffice(done(copy.exportOffice()).bytes, 'Off.docx', host)))).toBe('hyphenation')
})
