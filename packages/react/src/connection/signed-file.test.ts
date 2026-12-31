import { describe, expect, it } from 'vitest'
import { until } from './small-answer-cases.ts'
import { open, ready, shown, type } from './small-file-cases.ts'
import { SmallServer } from './small-server-cases.ts'
import { promised } from './page-runner.ts'

describe('a file with a digital signature in the browser', () => {
  it('F10 lets nobody type before a person has ended the signature, and then everybody', async () => {
    const server = new SmallServer(() => 2)
    server.sign()
    const ana = await open(server, 'ana'),
      ben = await open(server, 'ben')
    await Promise.all([ready(ana), ready(ben)])
    expect(ana.view()).toMatchObject({ signed: true, role: 'viewer', hasRole: 'editor' })
    expect(ana.edit([{ edit: 'write', key: 'a', value: 7 }], 'Wrote 7')?.refusal.message).toMatch(/digitally signed/)
    expect(server.changes).toHaveLength(0)
    await promised(ana.endSignature)
    await until(() => !ana.view().signed && !ben.view().signed, 'both may type')
    expect([ana.view().role, ben.view().role]).toEqual(['editor', 'editor'])
    type(ben, 'a', 7)
    await until(() => shown(ana, 'a') === 7, 'the change is there')
    ana.close()
    ben.close()
  })
})
