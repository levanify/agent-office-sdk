import { packFiles, unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given, openFiles, sent, sheetWith } from './changed-in-office.ts'

it('F05 E03 does not open a workbook as an empty sheet when the part with its cells is missing [cap:SH-73]', async () => {
  const files = await openFiles()
  try {
    const { acme, boss } = files
    const plain = await sheetWith(boss, 'Plan', [[21, '=A1*2']], acme.shared),
      whole = [...unpackFiles(await given(boss, plain))],
      text = new TextDecoder(),
      damaged = [
        whole.filter(([path]) => path !== 'xl/worksheets/sheet1.xml'),
        whole.map(([path, bytes]) =>
          path === 'xl/_rels/workbook.xml.rels'
            ? ([
                path,
                new TextEncoder().encode(
                  text.decode(bytes).replace(/<Relationship [^>]*Target="worksheets\/sheet1\.xml"[^>]*\/>/, ''),
                ),
              ] as const)
            : ([path, bytes] as const),
        ),
      ]
    for (const parts of damaged) {
      const name = await sent(
        boss,
        'Damaged.xlsx',
        packFiles(parts.map(([path, bytes]) => ({ path, bytes, squeeze: true }))),
      )
      const reply = await boss.send('create', {
        type: 'spreadsheet',
        title: 'Damaged',
        in: acme.shared,
        from: name,
        asNew: true,
        changeId: boss.changeId(),
      })
      expect(reply).toHaveProperty('refused', 'invalid')
      expect(JSON.stringify(reply)).toContain('The cells of a sheet are missing')
    }
  } finally {
    await files.close()
  }
}, 120_000)
