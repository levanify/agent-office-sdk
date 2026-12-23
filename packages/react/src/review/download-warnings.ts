import { stateWords } from '@office/core'
import type { DownloadReady } from '../connection/papers.ts'

export const warningTitle = ({ notCurrent, notCheckable, notExact }: DownloadReady): string =>
  notCurrent.length > 0
    ? 'Some numbers in it are not current'
    : notCheckable > 0
      ? 'Some numbers in it could not be checked'
      : notExact.length > 0
        ? 'Some of it looks different in this file'
        : 'Before you download'
export const staleValue = ({ state, lastKnown, now, formulaRemoved }: DownloadReady['notCurrent'][number]): string =>
  [
    `${stateWords[state] ?? state}${lastKnown === undefined || lastKnown === null ? '' : `, shown as ${String(lastKnown)}`}`,
    ...(now === undefined ? [] : [`now ${now}`]),
    ...(formulaRemoved === true ? ['its formula is left out'] : []),
  ].join(', ')
