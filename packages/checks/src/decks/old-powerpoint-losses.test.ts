import { isRefusal } from '@office/core'
import { readOffice } from '@office/deck'
import { expect, it } from 'vitest'
import { oldFile, type OldFile } from './ppt-file.ts'

const always = 'This PowerPoint 97–2003 file was turned into a new deck. Download it as PPTX'
function told(file: Omit<OldFile, 'slides'>, looks: readonly (readonly [number, number])[] = []): readonly string[] {
  const text = { type: 4, words: 'See more', link: [0, 3] } as const,
    boxes = [{ kind: 1, place: [288, 173, 5_472, 893], looks, text }] as const,
    arrived = readOffice(oldFile({ ...file, slides: [{ boxes }] }), 'Old.ppt')
  if (isRefusal(arrived)) throw new Error(arrived.message)
  return arrived.notes
}
it('F04 says that links to slides, files and programs of a PPT file were left out, and keeps web links [cap:SL-55]', () => {
  const lost = 'Links to slides, files and programs of this file were left out'
  expect(told({ link: 'C:\\Plans\\Costs.xls' })).toEqual([always, lost])
  expect(told({ link: '3,257,Costs' })).toEqual([always, lost])
  expect(told({ link: 'https://example.com/plan' })).toEqual([always])
  expect(told({ link: 'mailto:nia@example.com' })).toEqual([always])
})
it('F04 says that shadows and 3-D looks of a PPT file were left out, only when a shape shows one [cap:SL-55]', () => {
  const lost = 'Shadows and 3-D looks of this file were left out',
    link = 'https://example.com/plan'
  expect(told({ link }, [[0x23f, 0x00020002]])).toEqual([always, lost])
  expect(told({ link }, [[0x2bf, 0x00080008]])).toEqual([always, lost])
  expect(told({ link }, [[0x23f, 0x00020000]])).toEqual([always])
})
it('F04 says that sounds and films of a PPT file were left out [cap:SL-55]', () => {
  expect(told({ link: 'https://example.com/plan', film: true })).toEqual([
    always,
    'Sounds and films of this file were left out',
  ])
})
