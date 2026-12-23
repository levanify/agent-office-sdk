import { refuse, type Refusal } from '@office/core'

export const noSignatureHere = 'The file is digitally signed, but this copy is not',
  signatureEnded = 'The digital signature that this file came with has ended. This copy is not signed'
export const ofADraft =
  'This is a copy of a draft. If somebody changes it and uploads it, it becomes a new file, and no change of this one. To go on in Office, merge the draft first, and then download the file'
const uploaded = 'This is the file as it was uploaded, without what was changed here since'
export const asUploaded = (type: string): string =>
  type === 'spreadsheet' ? `${uploaded}. Excel and other programs show its results as they were saved` : uploaded
export const forTheAddIn =
  'This copy keeps all formulas. Refresh it in Excel with the add-in. On a computer without the add-in, a number in it can be wrong without looking wrong'
export const notChecked =
  'We could not check this file for results that are not current or a signature that has ended, because it is too large or this server is too busy'
export const tooLargeToWrite = (title: string): Refusal =>
  refuse(
    'too_large',
    `"${title}" is too large for a new copy on this server. If it was uploaded, somebody who may edit it can still download it as it was uploaded. For a new copy, split it into smaller files`,
  )
