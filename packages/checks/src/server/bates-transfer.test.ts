import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { finishMove, moveIn, moveOut, newMoveKey, openMovedIn, pdfPages, People, peopleFile } from '@office/server'
import { expect, it } from 'vitest'
import { sent } from './changed-in-office.ts'
import { pdfPlace } from './pdf-edits.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { Caller, company, good, idIn, openOffice } from './test-office.ts'

it('L09 retains PDF Bates reservations across bin recovery and an encrypted transfer to another server [cap:PD-28] [cap:CMD-PDF-BATES]', async () => {
  const outside = await mkdtemp(join(tmpdir(), 'pdf-bates-'))
  const launch = async (name: string) => {
    const { place, port } = await pdfPlace()
    const files = { list: join(outside, name + '.txt'), number: join(outside, name + '-last') }
    const office = openOffice(place, { types: [pdfPages()], outside: files, origin: 'http://127.0.0.1:' + port })
    await office.listen({ port })
    return { place, office, files }
  }
  const here = await launch('here')
  try {
    const there = await launch('there')
    try {
      const { boss, id: organisation } = await company(here.office, 'moving')
      const create = async (who: Caller, bytes: Buffer) =>
        who.send('create', {
          type: 'pdf',
          title: 'Incoming',
          asNew: true,
          from: await sent(who, 'incoming.pdf', bytes),
          changeId: who.changeId(),
        })
      const id = idIn(good(await create(boss, placedPdf())))
      await boss.edit(id, [{ edit: 'bates', pages: 'all', prefix: 'DOC-', start: 9, padding: 4 }])
      const file = await fetch(idIn(await boss.do('download', { id, format: 'pdf' }), 'url'))
      expect(file.status).toBe(200)
      const bytes = Buffer.from(await file.arrayBuffer())
      good(await boss.approve(await boss.send('delete', { id, changeId: boss.changeId() })))
      expect(await create(boss, bytes)).toHaveProperty('refused', 'changed_since')
      expect(await boss.do('restore', { id, baseRevision: 1 })).toMatchObject({ status: 'done' })
      const own = newMoveKey()
      good(await here.office.settings.askToMove(boss.key, own.code, new Date()))
      await here.place.database.ask('update move_out set goes_from = now() where organisation_id = $1', [organisation])
      const from = await mkdtemp(join(outside, 'move-'))
      await moveOut({ owner: here.place.database.owner, files: here.place.folder, organisation, to: from })
      const importFiles = () =>
        moveIn({ owner: there.place.database.owner, files: there.place.folder, from, privateKey: own.privateKey })
      expect(await importFiles()).toMatchObject({ waitsFor: 'people' })
      const email = 'owner@own.test'
      const path = join(from, peopleFile)
      const list = People.parse(JSON.parse(await readFile(path, 'utf8')))
      expect(list.people).toHaveLength(1)
      await writeFile(
        path,
        JSON.stringify({ ...list, approvedBy: 'Boss', people: list.people.map((p) => ({ ...p, signsInAs: email })) }),
      )
      const done = await importFiles()
      if (done.waitsFor !== 'opening') throw Error('Expected approval')
      const opening = await finishMove({
        owner: here.place.database.owner,
        outside: here.files,
        organisation,
        receipt: done.receipt,
      })
      const links = await openMovedIn({
        owner: there.place.database.owner,
        from,
        organisation,
        opening,
        outside: there.files,
      })
      const signIn = there.office.signIn
      const { arrival } = await signIn.arrive({
        issuer: 'https://own',
        subject: email,
        email,
        emailChecked: true,
        name: 'New name',
      })
      expect(await signIn.acceptInvite(arrival, links[0]?.key ?? '')).toBe(organisation)
      const next = new Caller(
        there.office,
        good(await signIn.start(arrival, good(await signIn.choose(arrival, organisation)).print)).key,
      )
      expect(await next.read(id, { what: 'object', place: 'pdf.pages' })).toMatchObject({
        objects: [{ pdf: { arrangement: { bates: 'DOC-0009' } } }, { pdf: { arrangement: { bates: 'DOC-0010' } } }],
      })
      expect(await create(next, bytes)).toHaveProperty('refused', 'changed_since')
    } finally {
      await there.office.close()
      await there.place.drop()
    }
  } finally {
    await here.office.close()
    await here.place.drop()
    await rm(outside, { recursive: true, force: true })
  }
}, 180000)
