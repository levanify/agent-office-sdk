import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'

const host = { context: shelfContext }
type Document = ReturnType<typeof documents.create>

function accepted<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}

function headings(file: Document) {
  const lines = accepted(file.read({ what: 'content' })).text ?? []
  const outline = accepted(file.read({ what: 'outline' })).outline ?? []
  return outline
    .filter((entry) => entry.depth !== undefined)
    .map(({ id, place, depth, parent }) => {
      const item = accepted(file.read({ what: 'object', place })).objects?.[0]
      const index = lines.findIndex((line) => line.id === id)
      if (index < 0 || id !== place || item?.id !== id)
        throw new Error('A duplicate heading did not resolve to its own paragraph')
      const start = lines.slice(0, index).reduce((position, line) => position + line.text.length + 1, 0)
      return {
        id,
        start,
        paragraph: index + 1,
        text: item.text,
        depth,
        parent: parent === undefined ? 0 : lines.findIndex((line) => line.id === parent) + 1,
        following: lines[index + 1]?.text,
      }
    })
}

export function movedHeadings() {
  const file = documents.create('Sales', host)
  try {
    const sales = { paragraph: 'Sales', named: 'Heading 1' },
      profit = { paragraph: 'Profit', named: 'Heading 3' }
    accepted(
      file.edit([
        {
          edit: 'insertBlocks',
          where: 'end',
          blocks: [sales, profit, { paragraph: 'North' }, sales, profit, { paragraph: 'South' }],
        },
      ]),
    )
    const before = headings(file)
    const blocks =
      accepted(file.read({ what: 'content' }))
        .text?.slice(0, 3)
        .map((line) => line.id) ?? []
    accepted(file.edit([{ edit: 'moveBlocks', blocks, where: 'end' }]))
    return { before, moved: headings(file), bytes: accepted(file.exportOffice()).bytes }
  } finally {
    file.dispose()
  }
}

export function reopenedHeadings(bytes: Uint8Array) {
  const file = accepted(documents.importOffice(bytes, 'Sales.docx', host))
  try {
    return headings(file)
  } finally {
    file.dispose()
  }
}
