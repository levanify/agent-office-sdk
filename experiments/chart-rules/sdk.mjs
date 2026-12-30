import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, openToDraw, plainTheme } from '../../packages/draw/src/public.ts'
import { checkPackage, OfficePackage, readXml, writeXml } from '../../packages/ooxml/src/public.ts'

const fonts = await loadFonts((name) => readFile(new URL('../../packages/draw/fonts/' + name, import.meta.url)))
const frame = { x: 0, y: 0, width: 600, height: 320 }

function drawing(tree) {
  const { opened } = openToDraw(tree)
  if (opened.kind === 'kept') throw new Error(opened.why)
  const result = drawChart(opened.chart, frame, fonts, plainTheme())
  if (!result.instructions.length) throw new Error('Empty chart')
  return result.instructions
}

function words(items) {
  return items.flatMap((item) => (item.kind === 'glyphs' ? [item.text] : item.inside ? words(item.inside) : []))
}

function compare(tree, picture) {
  const other = drawing(tree)
  if (JSON.stringify(other) === JSON.stringify(picture)) return { same: true }
  return { same: false, before: words(picture), after: words(other) }
}

const [path, part, requests] = process.argv.slice(2)
const pkg = OfficePackage.open(await readFile(path))
const original = pkg.xml(part)
if (!original || checkPackage(pkg).length) throw new Error('Invalid seed ' + path)
const picture = drawing(original)
const cases = JSON.parse(await readFile(requests, 'utf8'))
const results = cases.map(({ id, xml, equivalent }) => {
  const tree = readXml(xml)
  pkg.setXml(part, tree)
  const saved = writeXml(pkg.xml(part), false)
  const faults = checkPackage(pkg)
  return {
    id,
    faults: [...new Set(faults.map((f) => f.kind + ' ' + f.place))].sort(),
    ...(saved === xml ? {} : { saved }),
    ...(equivalent ? compare(tree, picture) : {}),
  }
})
console.log(JSON.stringify(results))
