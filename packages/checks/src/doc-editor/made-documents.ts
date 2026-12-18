import { OpenArtifact, type Context, type RawEdit } from '@office/core'
import { doc } from '@office/doc'
import { contextFrom, did, sampleSteps } from '../documents/sample-document.ts'

const flag = 'iVBORw0KGgoAAAANSUhEUgAAADwAAAAoCAMAAACVZWnNAAAACVBMVEUfTnn///8udbYHwbsWAAAAVElEQVR42u3VOw4AIAwC0OL9D+1oTGpDg7+h7G8ErIWxOIW/wBjJYsxJYYDSnF1o0vqata6mraf3YoDXhQtfxu+KofVZWxJtw7T11HZbe4z65xO4A7WcCXx3JeXHAAAAAElFTkSuQmCC'
const flagBytes = (): Uint8Array => Uint8Array.from(atob(flag), (c) => c.charCodeAt(0))
export function sampleWithComment(): Uint8Array {
  const file = new OpenArtifact(doc, doc.empty('Second quarter')), made = contextFrom('s'), context: Context = { ...made, upload: (id) => (id === 'u_logo' ? { bytes: flagBytes(), type: 'image/png', name: 'flag.png' } : made.upload(id)) }, ben = { ...context, author: 'u_ben', authorName: 'Ben' }
  for (const step of sampleSteps) did(file, [step], context)
  did(file, [{ edit: 'setPosition', shapes: ['picture 1'], width: 120 }], context)
  did(file, [{ edit: 'addComment', at: 'paragraph 4', text: 'Is this the number after the audit?' }], ben)
  return file.save()
}
const words = 'Revenue grew in the third quarter led by retail while costs rose more slowly and the operating margin widened because input prices eased across most of the regions that we follow'.split(' ')
export function longDocument(parts: number): Uint8Array {
  const file = new OpenArtifact(doc, doc.empty('A long report')), context = contextFrom('l')
  let at = 0
  const sentence = (): string => `${Array.from({ length: 90 }, () => { at = (at * 7 + 3) % 1009; return words[at % words.length] ?? '' }).join(' ')}.`
  const blocks = Array.from({ length: parts }, (_, part) => [{ paragraph: `Part ${part + 1}`, named: 'Heading 1' }, ...Array.from({ length: 8 }, () => ({ paragraph: sentence() })), { table: { rows: Array.from({ length: 12 }, (_row, r) => [`Row ${r + 1}`, '48.2', '56.9', '18%']), headerRows: 1 } }]).flat()
  const steps: readonly RawEdit[] = [{ edit: 'insertBlocks', where: 'start', blocks }, { edit: 'setHeaderFooter', kind: 'footer', content: [{ paragraph: [{ text: 'Page ' }, { field: 'page' }, { text: ' of ' }, { field: 'pages' }] }] }]
  for (const step of steps) did(file, [step], context)
  return file.save()
}
