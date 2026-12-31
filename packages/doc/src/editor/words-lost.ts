import { Result } from 'effect'
import { readAs } from '@office/core'
import type { StoredEdit } from '@office/core'
import { everyElement, type Element } from '@office/ooxml'
import { objectCharacter, readInline } from '../model/inline.ts'
import { readBlocks, readKept, Steps } from '../model/steps.ts'

const wordsIn = (e: Element): readonly string[] =>
  [...everyElement(e)]
    .filter((p) => p.name === 'w:p')
    .map((p) => readInline(p).text.replaceAll(objectCharacter, '').trim())
    .filter((text) => text !== '')
export const wordsLost = (edits: readonly StoredEdit[]): string =>
  edits
    .flatMap(({ recorded }) => {
      const made = readAs(Steps, recorded)
      return Result.isSuccess(made)
        ? made.success.steps.flatMap((s) =>
            s.kind === 'instead'
              ? wordsIn(readKept(s.xml))
              : s.kind === 'put'
                ? readBlocks(s.xml).flatMap(wordsIn)
                : [],
          )
        : []
    })
    .join('\n')
