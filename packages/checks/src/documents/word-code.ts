import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'

const host = { context: shelfContext }
const source = '{\n\t"rate": 3,  \n\n  "paid": true\n}  '
type Document = ReturnType<typeof documents.create>
function accepted<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw Error(answer.message)
  return answer
}
function samples(file: Document) {
  const lines = accepted(file.read({ what: 'content' })).text ?? []
  return lines.map(({ id }, i) => {
    const entry = accepted(file.read({ what: 'object', place: id })).objects?.[0]
    if (entry === undefined || id !== entry.id) throw Error('Paragraph lost on reopen')
    const colours = ['"rate"', '3', 'true'].map((word) => {
      const at = source.indexOf(word)
      return entry.runs?.find((r) => r.from <= at && r.to > at)?.colour?.toUpperCase()
    })
    return { paragraph: i + 1, text: entry.text, colours, fonts: [...new Set(entry.runs?.map((r) => r.font))] }
  })
}
export function codeDocument() {
  const file = documents.create('Literal source', host)
  try {
    accepted(
      file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'JSON' }, { paragraph: 'Plain' }] }]),
    )
    accepted(
      file.edit([
        { edit: 'setText', at: 'paragraph 1', text: { language: 'json', theme: 'dark', source } },
        { edit: 'setText', at: 'paragraph 2', text: { language: 'plain', theme: 'light', source } },
      ]),
    )
    return { before: samples(file), bytes: accepted(file.exportOffice()).bytes }
  } finally {
    file.dispose()
  }
}
export function reopenedCode(bytes: Uint8Array) {
  const file = accepted(documents.importOffice(bytes, 'Literal.docx', host))
  try {
    return samples(file)
  } finally {
    file.dispose()
  }
}
