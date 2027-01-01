import { expect, it } from 'vitest'
import { readXml, type Element } from '@office/ooxml'
import { keptXml, markOfTree } from '../model/steps.ts'
import { wordsLost } from './words-lost.ts'

const main = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  says = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`,
  typed = (text: string): Element => readXml(says(text).replace('<w:p>', `<w:p ${main}>`))

it('E05 gives back what was typed and added when an edit could not be replayed, and nothing of other edits [cap:DO-63]', () => {
  const instead = {
      kind: 'instead',
      of: 'k_1',
      was: markOfTree(typed('The rent')),
      xml: keptXml(typed('The rent rises in May')),
    },
    put = {
      kind: 'put',
      inside: 'k_2',
      after: 'k_1',
      xml: keptXml(readXml(`<w:body ${main}>${says('Ask the landlord')}${says(' ')}</w:body>`)),
    }
  expect(
    wordsLost([
      { edit: 'setText', version: 1, recorded: { steps: [instead] } },
      { edit: 'rename', version: 1, recorded: { title: 'Lease' } },
      { edit: 'insertBlocks', version: 1, recorded: { steps: [put] } },
    ]),
  ).toBe('The rent rises in May\nAsk the landlord')
})
