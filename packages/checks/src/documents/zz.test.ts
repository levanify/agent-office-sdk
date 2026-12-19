import { it } from 'vitest'
import { writeFileSync } from 'node:fs'
import { openSnapshot, snapshotFor, read } from '@office/doc'
import { writeXml } from '@office/ooxml'
import { opened, p, picture, run, withPart } from './document-xml.ts'
import { documentWith } from './tracked-document.ts'
const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
it('x', () => {
    const pack = withPart(documentWith(p(run('Open'), picture('rIdPic')) + p(`<w:hyperlink r:id="rIdPicture1">${run('A link')}</w:hyperlink>`) + p(run('Last'))), 'word/media/image1.png', png, 'image/png', { id: 'rIdPic', kind: 'image' })
    const file = opened(pack), full = openSnapshot(file.save())
    full.relate(full.main, 'rIdPicture1', { type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', target: 'https://example.com/', external: true })
  const v = openSnapshot(snapshotFor(full, 'viewer'))
  writeFileSync('/private/tmp/claude-501/s/267553163435/scratchpad/doc-text/zz.txt', JSON.stringify(v.part(v.main)?.relations) + '\n' + writeXml(v.tree(v.main)!, false) + JSON.stringify(read(full, { what: 'content', place: undefined, after: undefined, limit: 100, role: 'viewer' })))
})
