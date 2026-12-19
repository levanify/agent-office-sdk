import { readFileSync, writeFileSync } from 'node:fs'
import { joinedTypes, picturePainter, registryOf, Workbench } from '../../server/src/public.ts'
const fonts = new URL('../../draw/fonts/', import.meta.url), types = registryOf(await joinedTypes(fonts)), read = types.get('document').readOffice(new Uint8Array(readFileSync('./reference/open-xml-sdk/test/DocumentFormat.OpenXml.Tests.Assets/assets/TestFiles/Strict01.docx')), 'Strict01.docx')
const bench = new Workbench(types, await picturePainter(fonts), (p) => { throw p }), of = { name: 'one', title: 'One', type: 'document', from: 1, revision: 1, snapshot: read.snapshot, changes: [] }
for (const role of ['editor', 'viewer']) for (let index = 0; index < 7; index++) {
  const its = await bench.carryOut({ name: 'picture', takes: { of, place: undefined, index, role } })
  if (its.bytes === undefined) console.log(role, index, its); else writeFileSync('/private/tmp/claude-501/s/267553163435/scratchpad/doc-text/strict/' + role + (index + 1) + '.png', its.bytes)
  console.log(role, index + 1, its.bytes?.length, its.notExact)
}
