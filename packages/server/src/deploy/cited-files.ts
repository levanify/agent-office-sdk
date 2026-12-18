import type { HasMargin } from '@office/draw'
import type { CitedFile } from '../artifacts/served-type.ts'

export const citedFiles = ({ margin, addressOf }: Pick<HasMargin, 'margin' | 'addressOf'>): readonly CitedFile[] =>
  margin.sources.flatMap(({ upload, page, at }) => (upload === undefined ? [] : [{ file: upload, page, shownAt: addressOf(at) ?? 'a place that is gone' }]))
