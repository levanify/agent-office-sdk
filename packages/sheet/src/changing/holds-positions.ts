import type { WorkbookReader } from '../model/workbook.ts'
import type { WhyNot } from './writing.ts'

export const whyNotShift = (book: WorkbookReader): WhyNot<'unsupported'> | undefined =>
  (book.unknownParts.length === 0 ? undefined : { reason: 'unsupported', message: `This workbook holds content that may point at cells, and we cannot move it along: ${book.unknownParts.slice(0, 5).join(', ')}. Do this edit in Excel, or remove that content there first` })
