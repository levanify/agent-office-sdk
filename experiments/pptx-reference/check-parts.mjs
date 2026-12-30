import { readFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { checkPackage, OfficePackage, readXml } from '../../packages/ooxml/src/public.ts'

const source = process.argv[2]
const rows = JSON.parse(await readFile(source, 'utf8'))
const results = []
let pack, last
for (const [index, { deck, part, xml }] of rows.entries()) {
  const key = deck + '/' + part
  if (key !== last) {
    pack = OfficePackage.open(await readFile(join(dirname(source), deck, deck + '.pptx')))
    if (!pack.xml(part) || checkPackage(pack).length) throw new Error('Bad seed ' + key)
    last = key
  }
  pack.setXml(part, readXml(xml))
  results.push({ index, faults: checkPackage(pack) })
}
console.log(JSON.stringify(results))
