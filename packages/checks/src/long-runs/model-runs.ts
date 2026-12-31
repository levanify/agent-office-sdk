import { saveSnapshot } from '@office/sheet'
import { startCalculating } from '../../../sheet/src/calculator/start-calculating.ts'
import { openSheet } from '../../../sheet/src/changing/on-the-rich-workbook.ts'
import { changeAtRandom } from '../engines/changed-at-random.ts'
import { modelFiles, openedModel } from '../engines/model-files.ts'
import type { LongRun } from './frame.ts'
import { wholeNumbers } from './sheet-chains.ts'

const madeHere = /^\s+at |^\w*Error$/
const withoutWords = (error: unknown): string =>
  error instanceof Error
    ? [error.name, ...(error.stack ?? '').split('\n').filter((line) => madeHere.test(line))].join('\n')
    : 'Something was thrown'
export const modelRuns = {
  'model-changes': {
    proves: 'N02',
    says: 'Numbers, formulas, names, changing references, INDIRECT, circles and undo on the real models. After each change the workbook is worked out again from the start, and has to be the same',
    length: 20,
    seconds: 900,
    numbers: wholeNumbers(5_381),
    opens: () => {
      const files = modelFiles(),
        opened = new Map<number, Uint8Array>()
      if (files.length === 0) throw new Error('The models are not in test-files')
      return {
        play: (turns, { seed, length }) => {
          const at = seed % files.length,
            file = files[at],
            bytes =
              opened.get(at) ??
              (file === undefined
                ? undefined
                : (() => {
                    const book = openedModel(file)
                    startCalculating(book)
                    return saveSnapshot(book)
                  })())
          if (bytes === undefined) return { wrong: 'There is no such model' }
          opened.set(at, bytes)
          turns.say(`model ${at + 1}`)
          try {
            const { wrong, counts } = changeAtRandom(openSheet(bytes), turns, length)
            return { wrong: wrong === undefined ? undefined : `Model ${at + 1}. ${wrong}`, counts }
          } catch (error) {
            throw new Error(`Model ${at + 1}. ${withoutWords(error)}`)
          }
        },
      }
    },
  },
} as const satisfies Readonly<Record<string, LongRun>>
