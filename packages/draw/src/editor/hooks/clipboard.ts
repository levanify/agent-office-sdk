export interface Clip { readonly text: string; readonly html: string }
export async function putOnClipboard({ text, html }: Clip): Promise<void> {
  await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob([text], { type: 'text/plain' }), 'text/html': new Blob([html], { type: 'text/html' }) })])
}
export async function readClipboard(): Promise<Clip> {
  const clip = { text: '', html: '' }
  for (const item of await navigator.clipboard.read()) {
    if (item.types.includes('text/plain')) clip.text ||= await (await item.getType('text/plain')).text()
    if (item.types.includes('text/html')) clip.html ||= await (await item.getType('text/html')).text()
  }
  return clip
}
