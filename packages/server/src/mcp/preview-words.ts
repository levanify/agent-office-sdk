import { previewMeaning, previewsIn } from '@office/core'

export function previewWords(installed: Pick<ReadonlyMap<string, unknown>, 'has'>): string {
  const previews = previewsIn(installed)
  if (previews.length === 0) return ''
  const each = previews.map(({ says, limits }) => `${says}. ${limits}`).join('\n')
  return `\n${each}\n${previewMeaning} Say so to the person before you make one. A PDF that you download from another kind of file is not a preview.`
}
