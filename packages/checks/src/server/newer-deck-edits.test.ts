import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles, sent } from './changed-in-office.ts'
import { everyEditOf, look, takesBack } from './every-edit-among-people.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn, joins, type Caller } from './test-office.ts'

const newer: ReadonlySet<string> = new Set([
  'addInk',
  'addMekko',
  'applyProofing',
  'copyFormat',
  'moveParagraphs',
  'setBuilds',
  'setDesignLayout',
  'setDiagram',
  'setMedia',
  'setModelView',
  'setNavigation',
  'setObject',
  'setPrintMaster',
  'setSection',
  'setShapePath',
  'setShow',
  'setSlideNumbers',
  'setSlideSize',
  'setTheme',
])
const Address = Schema.Struct({ url: Schema.String })
async function partsOf(who: Caller, id: string): Promise<{ readonly file: Uint8Array; readonly parts: object }> {
  const { url } = Schema.decodeUnknownSync(Address)(await who.do('download', { id, format: 'office' })),
    file = new Uint8Array(await (await fetch(url)).arrayBuffer()),
    pack = OfficePackage.open(file)
  return {
    file,
    parts: Object.fromEntries(
      pack.paths
        .filter((path) => !path.startsWith('docProps/'))
        .toSorted((a, b) => (a < b ? -1 : 1))
        .map((path) => [path, Buffer.from(pack.bytes(path) ?? []).toString('base64')]),
    ),
  }
}
async function tried(surface: 'http' | 'mcp'): Promise<readonly string[]> {
  const files = await openFiles()
  try {
    const { office, acme, origin } = files,
      key = await agentOf(await joins(office, acme, 'clara', 'editor')),
      agent = surface === 'mcp' ? overMcp(key, origin) : overHttp(key, origin).caller,
      every = await everyEditOf(files, 'deck', agent),
      wrong: string[] = [],
      seen: string[] = []
    for (const trial of every.trials.filter(({ edit }) => newer.has(edit.edit))) {
      const name = trial.edit.edit
      seen.push(name)
      const { id, edit, done } = await every.ready(trial),
        before = await partsOf(agent, id),
        answer = await every.ask(agent, id, await look(agent, id), edit)
      if (answer.is === 'refused') {
        wrong.push(`${name}: ${answer.says}`)
        continue
      }
      const after = await partsOf(agent, id)
      if (JSON.stringify(after.parts) === JSON.stringify(before.parts)) wrong.push(`${name}: the PPTX did not change`)
      const from = await sent(agent, `${name}.pptx`, after.file),
        copy = idIn(await agent.do('create', { type: 'deck', title: name, in: acme.shared, from })),
        again = await partsOf(agent, copy)
      if (JSON.stringify(again.parts) !== JSON.stringify(after.parts))
        wrong.push(`${name}: the reopened PPTX is not the same`)
      const undone = await takesBack(agent, [answer.change])
      if (undone !== undefined) wrong.push(`${name}: undo was refused. ${undone}`)
      else if (JSON.stringify((await partsOf(agent, id)).parts) !== JSON.stringify(before.parts))
        wrong.push(`${name}: undo did not bring the file back`)
      await takesBack(files.mia, done.toReversed())
    }
    expect(seen.toSorted((a, b) => (a < b ? -1 : 1))).toEqual([...newer])
    return wrong
  } finally {
    await files.close()
  }
}
it('P05 E01 an agent makes each newer deck edit over HTTP, reopens its PPTX and takes it back [cap:ACTION-EDIT] [cap:ACTION-UNDO]', async () => {
  expect(await tried('http')).toEqual([])
}, 240_000)
it('P05 E01 an agent makes each newer deck edit over MCP, reopens its PPTX and takes it back [cap:ACTION-EDIT] [cap:ACTION-UNDO]', async () => {
  expect(await tried('mcp')).toEqual([])
}, 240_000)
