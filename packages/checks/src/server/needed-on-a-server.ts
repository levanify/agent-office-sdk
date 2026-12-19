import type { RawEdit } from '@office/core'

export interface Needed { readonly before?: readonly RawEdit[]; readonly edit?: RawEdit; readonly isFromExcel?: true }
type OfType = Readonly<Record<string, Needed>>
const source = { artifact: 'a_1', address: 'Model!C12' }, onSheet = [{ edit: 'linkTo', at: 'Revenue!F8', ...source }], inText = [{ edit: 'linkTo', at: 'paragraph 1', part: { from: 0, to: 0 }, ...source }]
const onComment = (at: string): OfType => { const before = [{ edit: 'addComment', at, text: 'Please check this' }]; return { replyToComment: { before }, editComment: { before }, resolveComment: { before }, deleteComment: { before } } }
export const cellsForExcel: readonly RawEdit[] = [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Rate', 3, 'Price', 5, 8], ['Twice', null, null, null, 4], ['Half', 6, null, null, 2], ['Ours', '=B3*2', '=E4*2', null, 7]] }]
export const neededOnAServer = {
  spreadsheet: {
    ...onComment('Revenue!A2'), updateLinks: { before: onSheet }, removeLink: { before: onSheet, edit: { edit: 'removeLink', at: 'Revenue!F8', oldIsFine: true } }, removeSource: { before: [{ edit: 'citeSource', at: 'Revenue!B9', web: 'https://example.com/' }] },
    setOutsideLinks: { isFromExcel: true }, confirmResults: { isFromExcel: true, before: [{ edit: 'setCells', at: 'Sheet1!E4', values: [[16]] }], edit: { edit: 'confirmResults', range: 'Sheet1!C4', oldIsFine: true } },
  },
  deck: onComment('Slide 1/Title 1'),
  document: { ...onComment('paragraph 1'), updateLinks: { before: inText }, removeLink: { before: inText, edit: { edit: 'removeLink', at: 'paragraph 1' } } },
} as const satisfies Readonly<Record<'spreadsheet' | 'deck' | 'document', OfType>>
