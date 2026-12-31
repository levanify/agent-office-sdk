import { Effect } from 'effect'
import { Lifetime } from '@office/draw/editor'
import { Calls } from './calls.ts'
import { FileConnection, type FileParts } from './file-connection.ts'
import { promised, type Work } from './page-runner.ts'
import { until } from './small-answer-cases.ts'
import { page, textOf, type Page, type Reader } from './small-page-cases.ts'
import type { SmallServer } from './small-server-cases.ts'
import { Wire } from './wire.ts'

export type Open = FileConnection<Reader, Page>
export async function open(
  server: SmallServer,
  id: string,
  more: Partial<FileParts<Reader, Page>> = {},
  ticket: Work<string> = Effect.succeed('t'),
): Promise<Open> {
  const door = server.doorFor(id, id),
    wire = new Wire(door, new Calls(door, new Lifetime(), () => undefined), ticket)
  const nothing = (): void => undefined
  return new FileConnection<Reader, Page>({
    type: page,
    wire,
    id: 'a_1',
    kind: 'spreadsheet',
    snapshot: await promised(wire.snapshot('a_1')),
    me: { id, name: id, colour: '#000', connection: '' },
    openFile: nothing,
    serverDoes: undefined,
    toReview: nothing,
    toApprove: nothing,
    othersChanged: nothing,
    placed: nothing,
    titled: nothing,
    mayLess: nothing,
    endedFor: nothing,
    onlyReads: () => false,
    stopped: nothing,
    kept: [],
    ...more,
  })
}
export const ready = (file: Open): Promise<void> => until(() => file.view().connected, 'connected')
export const type = (file: Open, key: string, value: number): void => {
  file.edit([{ edit: 'write', key, value }], `Wrote ${value} in ${key}`)
}
export const shown = (file: Open, key: string): number | undefined => file.view().reader.values.get(key)
export const same = (server: SmallServer, ...files: readonly Open[]): Promise<void> =>
  until(
    () => files.every((f) => f.view().waiting === 0 && textOf(f.view().reader) === server.text),
    'everyone has the same file',
  )
