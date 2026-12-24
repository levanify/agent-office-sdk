import { pdf } from '../public.ts'
export function initialCommands() {
  const all: string[] = pdf.edits.map((command) => command.name).sort()
  const original = ['imageRotation', 'setBookmarks', 'setLinkTarget']
  const extra = all.filter((name) => !original.includes(name))
  if (
    JSON.stringify(extra) !==
    JSON.stringify([
      'addPagePicture',
      'addPageText',
      'bates',
      'deletePages',
      'editPagePictures',
      'editPageText',
      'editText',
      'fill',
      'formField',
      'highlight',
      'imageCrop',
      'imageOrder',
      'ink',
      'insertImage',
      'insertPage',
      'movePages',
      'pageBoxes',
      'pageFurniture',
      'removeAnnotation',
      'replacePageText',
      'replaceText',
      'replyAnnotation',
      'reviewAnnotation',
      'rotatePages',
      'setImageBounds',
      'setLayer',
      'setPdfLink',
      'setTextBounds',
      'setTextBox',
      'setTextStyle',
      'stamp',
      'strike',
      'underline',
      'watermark',
    ])
  )
    throw Error('Unexpected PDF commands ' + JSON.stringify(extra))
  return all.filter((name) => original.includes(name))
}
