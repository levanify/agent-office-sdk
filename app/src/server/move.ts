import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import {
  archiveFile,
  CannotMove,
  CannotOpen,
  CannotStart,
  finishMove,
  forgetMovedIn,
  keysFile,
  moveIn,
  moveOut,
  newMoveKey,
  openMovedIn,
  stayHere,
} from '@office/server/effect'
import { Effect, Schema } from 'effect'
import { placeHere, type Place } from './place-here.ts'
import { outside } from './outside.ts'
import { command, ifThere, report, tell } from './run.ts'

const how = `On the new server:
  code                                      shows the code of this server, for the page /organisation/move of the old one
  in <folder>                               reads everything. This server has to know the same people as the old one
  open <organisation> <code>                lets people in, with the code that the old server has shown
  forget <organisation>                     removes what was read, as long as it was never opened
On the old server:
  out <organisation> <folder>               writes the archive and its keys. Nobody can open the organisation from then on
  finish <organisation> <receipt>           closes it here for good, and shows the code that opens it on the new server
  stay <organisation>                       opens it here again, as long as it was not finished`
const readKey = Schema.decodeUnknownEffect(
  Schema.fromJsonString(Schema.Struct({ code: Schema.String, privateKey: Schema.String })),
)
const ownKey = Effect.fn('ownKey')(function* (files: string) {
  const file = join(files, 'move-key.json'),
    there = yield* ifThere(() => readFile(file, 'utf8'))
  if (there !== undefined)
    return yield* readKey(there).pipe(Effect.catchTag('SchemaError', (error) => Effect.die(error)))
  const key = newMoveKey()
  yield* outside(() => mkdir(files, { recursive: true }))
  yield* outside(() => writeFile(file, JSON.stringify(key), { mode: 0o600, flag: 'wx' }))
  return key
})
const takeIn = Effect.fn('takeIn')(function* ({ owner, files }: Place, folder: string) {
  const done = yield* moveIn({ owner, files, from: resolve(folder), privateKey: (yield* ownKey(files)).privateKey })
  tell(
    `Everything was read and compared. Nobody can open it yet.\nThe ID is ${done.organisation}. Give this receipt to the old server:\n${done.receipt}`,
  )
})
const copyOut = Effect.fn('copyOut')(function* ({ owner, files }: Place, organisation: string, folder: string) {
  const done = yield* moveOut({ owner, files, organisation, to: resolve(folder) })
  tell(
    `${done.name} is in ${resolve(folder)}: ${done.rows} rows and ${done.files} stored files.${done.leftOut === 0 ? '' : ` ${done.leftOut} restricted files are in the bin and stay behind.`} Nobody can open ${done.name} now.`,
  )
  tell(
    `Send ${archiveFile} and ${keysFile} on two different ways. Only the new server can open the keys. When it has read everything, it shows a receipt. Then use "finish" here. To call it off, use "stay".`,
  )
})
const move = Effect.fn('move')(function* ([what, first, second]: readonly string[]) {
  if (what === undefined) return yield* new CannotMove({ reason: 'how', message: how })
  const here = yield* placeHere,
    { owner, files, outside } = here
  if (what === 'code') {
    tell((yield* ownKey(files)).code)
    return
  }
  if (what === 'in' && first !== undefined) {
    yield* takeIn(here, first)
    return
  }
  if (what === 'open' && first !== undefined && second !== undefined) {
    yield* openMovedIn({ owner, outside, organisation: first, opening: second })
    tell('It is open. Everybody signs in as always.')
    return
  }
  if (what === 'forget' && first !== undefined) {
    yield* forgetMovedIn({ owner, files, organisation: first })
    tell('It is gone from this server.')
    return
  }
  if (what === 'out' && first !== undefined && second !== undefined) {
    yield* copyOut(here, first, second)
    return
  }
  if (what === 'finish' && first !== undefined && second !== undefined) {
    tell(
      `It is closed here for good, and is deleted after 30 days. This code opens it on the new server:\n${yield* finishMove({ owner, outside, organisation: first, receipt: second })}`,
    )
    return
  }
  if (what === 'stay' && first !== undefined) {
    yield* stayHere(owner, first)
    tell('It is open here again. The archive is worth nothing now. Delete it.')
    return
  }
  return yield* new CannotMove({ reason: 'how', message: how })
})
command(move(process.argv.slice(2)), (error) => {
  if (error instanceof CannotMove || error instanceof CannotOpen || error instanceof CannotStart)
    process.stderr.write(`${error.message}\n`)
  else report(error)
})
