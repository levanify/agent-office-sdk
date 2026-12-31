import { expect, it } from 'vitest'
import { open, ready, same, shown, type } from './small-file-cases.ts'
import { SmallServer } from './small-server-cases.ts'
import type { Recovery } from './edit-journal.ts'

it('P03 guards the session after a failed journal write during an outage [cap:SH-67] [cap:DO-63]', async () => {
  const server = new SmallServer()
  let active = true
  const recovery: Recovery = {
    service: 'https://office.example',
    organisation: 'o_1',
    session: 'session-1',
    generation: 'g1',
    current: () => active,
    read: () => undefined,
    replace: () => false,
  }
  const file = await open(server, 'ana', { recovery })
  try {
    await ready(file)
    server.goAway('away')
    type(file, 'a', 66)
    expect(file.view().notices.map((n) => n.message)).toContain(
      'Local recovery is unavailable. Keep this file open until your changes are saved.',
    )
    active = false
    server.comeBack()
    file.refresh()
    await ready(file)
    await same(server, file)
    expect(server.changes).toHaveLength(0)
    expect(shown(file, 'a')).toBe(1)
    expect(file.view().toAsk).toEqual([])
  } finally {
    file.close()
  }
})
