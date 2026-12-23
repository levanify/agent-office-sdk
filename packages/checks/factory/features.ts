import { codeNow, ranOn } from './release/all-tests.ts'
import { baseline } from './runtime/inventory.ts'
import { verifyAt } from './expanded/verify.ts'
import { catalogue } from './reports/feature-catalogue.ts'
import { writeCatalogue } from './reports/catalogue-page.ts'

const root = process.cwd()
const code = await codeNow(root)
const ran = await ranOn(root, code, await baseline(root))
const registry = await verifyAt(root, ran)
const speed = await ranOn(root, code, await baseline(root, 'speed'), 'speed')
const items = await catalogue(root, code, registry, ran === undefined ? undefined : [...ran, ...(speed ?? [])])
const after = await codeNow(root)
if (after.commit !== code.commit || after.isClean !== code.isClean)
  throw Error('Source changed. Rebuild the catalogue.')
await writeCatalogue(root, code.commit.slice(0, 8) + (code.isClean ? '' : ' · working copy'), items)
if (registry.errors.length > 0)
  throw Error('Registry errors. Check the expanded verification report before using this snapshot.')
