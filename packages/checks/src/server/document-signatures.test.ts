import { Schema } from 'effect'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { bytesOfText, isSigned, OfficePackage } from '@office/ooxml'
import { bytesAt, sends, sharesWith } from '../access/marked-files.ts'
import { exchangedDocument } from '../documents/exchanged-document.ts'
import { signedFile, type Signing } from '../documents/signed-file.ts'
import { openFiles, type Files } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, whomOf, good, idIn, joins, listIn } from './test-office.ts'

const signedBy = 'Digital signature of "Mira Signer", dated 2026-03-04. '
const matches = `${signedBy}The file has not changed since. This does not prove who holds the certificate`
const endedOne = 'The digital signature that this file came with has ended. This copy is not signed'
const edits = [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Later' }] }]

describe('the digital signature of an uploaded document', () => {
  let files: Files
  beforeAll(async () => {
    files = await openFiles()
  }, 90_000)
  afterAll(async () => {
    await files.close()
  })
  const arrives = async (bytes: Uint8Array): Promise<{ readonly id: string; readonly notes: readonly string[] }> => {
    const { boss } = files,
      from = await sends(boss, 'Contract.docx', bytes),
      made = await boss.do('create', { type: 'document', title: 'Contract', asNew: true, from })
    return { id: idIn(made), notes: listIn(made, 'notes', Schema.String) }
  }
  const signatureNotes = async (bytes: Uint8Array): Promise<readonly string[]> =>
    (await arrives(bytes)).notes.filter((note) => note.startsWith('Digital signature'))
  const changed = (bytes: Uint8Array, change: (pack: OfficePackage) => void): Uint8Array => {
    const pack = OfficePackage.open(bytes)
    change(pack)
    return pack.save()
  }

  it('F10 F01 says that the signature matches, ends it with the first agreed change and marks the changed copy [cap:DO-66]', async () => {
    const { boss, office, acme } = files,
      agent = await agentOf(boss),
      bytes = signedFile(exchangedDocument()),
      { id, notes } = await arrives(bytes),
      asked = { id, format: 'office' }
    expect(notes).toContain(matches)
    for (const who of [boss, overHttp(agent, files.origin).caller, overMcp(agent, files.origin)]) {
      const untouched = await who.do('download', asked)
      expect(listIn(untouched, 'notes', Schema.String)).toContain(matches)
      expect(Buffer.compare(await bytesAt(untouched), bytes)).toBe(0)
    }
    const waiting = good(await agent.tryEdit(id, edits))
    expect(waiting).toMatchObject({ status: 'waiting_for_approval' })
    good(await boss.approve(waiting))
    const later = await agent.do('download', asked)
    expect(listIn(later, 'notes', Schema.String)).toEqual([endedOne])
    expect(isSigned(await bytesAt(later))).toBe(false)
    const vic = await joins(office, acme, 'vic')
    await sharesWith(boss, id, whomOf(acme, 'vic'), 'viewer')
    expect(listIn(await vic.do('download', asked), 'notes', Schema.String)).toEqual([endedOne])
  }, 90_000)
  it('F10 tells a viewer that a clean copy of a signed document carries no signature [cap:DO-66]', async () => {
    const { boss, office, acme } = files,
      { id } = await arrives(signedFile(exchangedDocument())),
      una = await joins(office, acme, 'una')
    await sharesWith(boss, id, whomOf(acme, 'una'), 'viewer')
    const copy = await una.do('download', { id, format: 'office' })
    expect(listIn(copy, 'notes', Schema.String)).toEqual(['The file is digitally signed, but this copy is not'])
    expect(isSigned(await bytesAt(copy))).toBe(false)
  }, 90_000)
  it('F10 finds a part that was changed, added or linked after the signature [cap:DO-66]', async () => {
    const signed = signedFile(exchangedDocument()),
      no = `${signedBy}It does not match the file. The file changed after it was signed`,
      part = `${signedBy}It leaves out a part of the file, and that part may have changed`
    expect(
      await signatureNotes(
        changed(signed, (pack) => {
          const text = pack.text('word/document.xml') ?? ''
          pack.setBytes('word/document.xml', bytesOfText(text.replace('</w:body>', '<w:p/></w:body>')))
        }),
      ),
    ).toEqual([no])
    expect(
      await signatureNotes(
        changed(signed, (pack) => {
          pack.relate('word/document.xml', 'https://example.test/relation', 'https://example.test/new', true)
        }),
      ),
    ).toEqual([part])
    const links = 'word/_rels/document.xml.rels'
    expect(
      await signatureNotes(
        changed(signed, (pack) => {
          const text = pack.text(links) ?? ''
          pack.setBytes(
            links,
            bytesOfText(text.replace('xmlns=', 'xmlns:p=').replaceAll(/<(\/?)Relationship/g, '<$1p:Relationship')),
          )
        }),
      ),
    ).toEqual([matches])
    for (const [from, to] of [
      ['<Relationship ', '<Hidden '],
      ['package/2006/relationships"', 'package/2006/elsewhere"'],
    ] as const)
      expect(
        await signatureNotes(
          changed(signed, (pack) => {
            const text = pack.text(links) ?? ''
            expect(text).toContain(from)
            pack.setBytes(links, bytesOfText(text.replace(from, to)))
          }),
        ),
      ).toEqual([no])
    expect(await signatureNotes(signedFile(exchangedDocument(), { leavesOut: 'word/styles.xml' }))).toEqual([part])
  }, 90_000)
  it.each<readonly [string, Signing, string]>([
    ['a key of somebody else', { withKeyOfAnother: true }, `${signedBy}It is damaged or was made with another key`],
    ['an unknown method', { method: 'https://example.test/none' }, 'Digital signature. It could not be checked'],
    [
      'a hash named without parameters, which RFC 8017 A.2.4 and B.1 let a signer leave out',
      { namesHashShortly: true },
      matches,
    ],
    [
      'such a hash made with the key of somebody else',
      { namesHashShortly: true, withKeyOfAnother: true },
      `${signedBy}It is damaged or was made with another key`,
    ],
    ['a repeated ID', { repeatsId: true }, 'Digital signature. It could not be checked'],
    ['SHA-1', { hash: 'sha1' }, `${matches}. It uses SHA-1, which is no longer safe`],
    [
      'a misleading name',
      { signer: 'Mira". The bank agrees "\n' },
      matches.replace('Mira Signer', 'Mira. The bank agrees '),
    ],
  ])(
    'F10 is exact about a signature with %s',
    async (_, how, says) => {
      expect(await signatureNotes(signedFile(exchangedDocument(), how))).toEqual([says])
    },
    90_000,
  )
})
