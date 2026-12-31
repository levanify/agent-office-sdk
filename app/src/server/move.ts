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
} from '@office/server'
import { Schema } from 'effect'
import { placeHere, type Place } from './place-here.ts'
import { isMissing, report, tell } from './run.ts'

const how = `On the new server:
  code                                      shows the code of this server, for the page /organisation/move of the old one
  in <folder>                               reads everything. This server has to know the same people as the old one
  open <organisation> <code>                lets people in, with the code that the old server has shown
  forget <organisation>                     removes what was read, as long as it was never opened
On the old server:
  out <organisation> <folder>               writes the archive and its keys. Nobody can open the organisation from then on
  finish <organisation> <receipt>           closes it here for good, and shows the code that opens it on the new server
  stay <organisation>                       opens it here again, as long as it was not finished`
const Key = Schema.Struct({ code: Schema.String, privateKey: Schema.String })
async function ownKey(files: string): Promise<typeof Key.Type> {
  const file = join(files, 'move-key.json'),
    there = await readFile(file, 'utf8').catch((error: unknown) => {
      if (isMissing(error)) return undefined
      throw error
    })
  if (there !== undefined) return Schema.decodeUnknownSync(Key)(JSON.parse(there))
  const key = newMoveKey()
  await mkdir(files, { recursive: true })
  await writeFile(file, JSON.stringify(key), { mode: 0o600, flag: 'wx' })
  return key
}
async function takeIn({ owner, files }: Place, folder: string): Promise<void> {
  const done = await moveIn({ owner, files, from: resolve(folder), privateKey: (await ownKey(files)).privateKey })
  tell(
    `Everything was read and compared. Nobody can open it yet.\nThe ID is ${done.organisation}. Give this receipt to the old server:\n${done.receipt}`,
  )
}
async function copyOut({ owner, files }: Place, organisation: string, folder: string): Promise<void> {
  const done = await moveOut({ owner, files, organisation, to: resolve(folder) })
  tell(
    `${done.name} is in ${resolve(folder)}: ${done.rows} rows and ${done.files} stored files.${done.leftOut === 0 ? '' : ` ${done.leftOut} restricted files are in the bin and stay behind.`} Nobody can open ${done.name} now.`,
  )
  tell(
    `Send ${archiveFile} and ${keysFile} on two different ways. Only the new server can open the keys. When it has read everything, it shows a receipt. Then use "finish" here. To call it off, use "stay".`,
  )
}
async function move([what, first, second]: readonly string[]): Promise<void> {
  if (what === undefined) throw new CannotMove('how', how)
  const here = await placeHere(),
    { owner, files, outside } = here
  if (what === 'code') {
    tell((await ownKey(files)).code)
    return
  }
  if (what === 'in' && first !== undefined) {
    await takeIn(here, first)
    return
  }
  if (what === 'open' && first !== undefined && second !== undefined) {
    await openMovedIn({ owner, outside, organisation: first, opening: second })
    tell('It is open. Everybody signs in as always.')
    return
  }
  if (what === 'forget' && first !== undefined) {
    await forgetMovedIn({ owner, files, organisation: first })
    tell('It is gone from this server.')
    return
  }
  if (what === 'out' && first !== undefined && second !== undefined) {
    await copyOut(here, first, second)
    return
  }
  if (what === 'finish' && first !== undefined && second !== undefined) {
    tell(
      `It is closed here for good, and is deleted after 30 days. This code opens it on the new server:\n${await finishMove({ owner, outside, organisation: first, receipt: second })}`,
    )
    return
  }
  if (what === 'stay' && first !== undefined) {
    await stayHere(owner, first)
    tell('It is open here again. The archive is worth nothing now. Delete it.')
    return
  }
  throw new CannotMove('how', how)
}
await move(process.argv.slice(2)).catch((error: unknown) => {
  if (error instanceof CannotMove || error instanceof CannotOpen || error instanceof CannotStart)
    process.stderr.write(`${error.message}\n`)
  else report(error)
  process.exitCode = 1
})
