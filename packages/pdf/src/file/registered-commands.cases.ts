import { pdf } from '../public.ts'
export function initialCommands() {
  const all: string[] = pdf.edits.map((command) => command.name).sort()
  const original = ['imageRotation', 'setBookmarks', 'setLinkTarget']
  const extra = all.filter((name) => !original.includes(name))
  if (
    JSON.stringify(extra) !==
    JSON.stringify([
      'editText',
      'highlight',
      'imageCrop',
      'imageOrder',
      'ink',
      'insertImage',
      'insertPage',
      'replaceText',
      'replyAnnotation',
      'reviewAnnotation',
      'setImageBounds',
      'setLayer',
      'setPdfLink',
      'setTextBounds',
      'setTextBox',
      'setTextStyle',
      'stamp',
      'strike',
      'underline',
    ])
  )
    throw Error('Unexpected PDF commands ' + JSON.stringify(extra))
  return all.filter((name) => original.includes(name))
}
