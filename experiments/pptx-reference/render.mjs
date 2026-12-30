import { readFile, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { decks } from '../../packages/deck/src/public.ts'
import { shelfContext } from '../../packages/draw/src/public.ts'
import { checkPackage, OfficePackage } from '../../packages/ooxml/src/public.ts'
import { picturePainter } from '../../packages/server/src/public.ts'

function accepted(result) {
  if (result.refused) throw new Error(result.message)
  return result
}

const painter = await picturePainter(new URL('../../packages/draw/fonts/', import.meta.url))
for (const file of process.argv.slice(2)) {
  const bytes = await readFile(file)
  const directory = dirname(file)
  const faults = checkPackage(OfficePackage.open(bytes))
  const session = accepted(decks.importOffice(bytes, 'Synthetic.pptx', { context: shelfContext }))
  try {
    const pages = accepted(session.pages(painter.fonts))
    const pdf = accepted(await painter.pdf(pages, 'Synthetic'))
    await writeFile(join(directory, 'sdk.pdf'), pdf.bytes)
    const png = []
    for (let i = 0; i < pages.count; i++) {
      const image = accepted(await painter.still(pages, i, { format: 'png', width: 1440 }))
      await writeFile(join(directory, `sdk-${i + 1}.png`), image.bytes)
      png.push(image.notExact)
    }
    await writeFile(join(directory, 'diagnostics.json'), JSON.stringify({ faults, pdf: pdf.notExact, png }, null, 2))
  } finally {
    session.dispose()
  }
}
