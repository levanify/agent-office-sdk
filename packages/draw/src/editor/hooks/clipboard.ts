import { asked, type Asked } from './page-runner.ts'

export interface Clip {
  readonly text: string
  readonly html: string
}
export const putOnClipboard = ({ text, html }: Clip): Asked<void> =>
  asked(() =>
    navigator.clipboard.write([
      new ClipboardItem({
        'text/plain': new Blob([text], { type: 'text/plain' }),
        'text/html': new Blob([html], { type: 'text/html' }),
      }),
    ]),
  )
async function read(): Promise<Clip> {
  const clip = { text: '', html: '' }
  for (const item of await navigator.clipboard.read()) {
    if (item.types.includes('text/plain')) clip.text ||= await (await item.getType('text/plain')).text()
    if (item.types.includes('text/html')) clip.html ||= await (await item.getType('text/html')).text()
  }
  return clip
}
export const readClipboard = (): Asked<Clip> => asked(read)
