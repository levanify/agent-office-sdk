import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import { archiveFile, CannotMove, CannotOpen, CannotStart, finishMove, forgetMovedIn, keysFile, moveIn, moveOut, newMoveKey, openMovedIn, stayHere } from '@office/server'
import { z } from 'zod'
import { placeHere, type Place } from './place-here.ts'
import { isMissing, report, tell } from './run.ts'

const how = `On the new server:
  code                                      shows the code of this server, for the page /organisation/move of the old one
  in <folder>                               writes the list of people. After it is filled in, reads everything
  open <folder> <organisation> <code>       lets people in, with the code that the old server has shown
  forget <organisation>                     removes what was read, as long as it was never opened
On the old server:
  out <organisation> <folder>               writes the archive and its keys. Nobody can open the organisation from then on
  finish <organisation> <receipt>           closes it here for good, and shows the code that opens it on the new server
  stay <organisation>                       opens it here again, as long as it was not finished`
const Key = z.object({ code: z.string(), privateKey: z.string() })
async function ownKey(files: string): Promise<z.infer<typeof Key>> {
  const file = join(files, 'move-key.json'), there = await readFile(file, 'utf8').catch((error: unknown) => { if (isMissing(error)) return undefined; throw error })
  if (there !== undefined) return Key.parse(JSON.parse(there))
  const key = newMoveKey()
  await mkdir(files, { recursive: true })
  await writeFile(file, JSON.stringify(key), { mode: 0o600, flag: 'wx' })
  return key
}
async function takeIn({ owner, files }: Place, folder: string): Promise<void> {
  const done = await moveIn({ owner, files, from: resolve(folder), privateKey: (await ownKey(files)).privateKey })
  if (done.waitsFor === 'people') { tell(`Nothing was read yet. Let an administrator fill in ${done.list}: at "signsInAs" the address that each person signs in with here, or null for who does not come along, and their own name at "approvedBy". Then call this again.`); return }
  tell(`Everything was read and compared. Nobody can open it yet.${done.stay.length === 0 ? '' : ` Not coming along: ${done.stay.join(', ')}.`}\nThe ID is ${done.organisation}. Give this receipt to the old server:\n${done.receipt}`)
}
async function letIn({ owner, outside, address }: Place, folder: string, organisation: string, opening: string): Promise<void> {
  const links = await openMovedIn({ owner, from: resolve(folder), organisation, opening, outside })
  tell('It is open. Send everybody their own link. It works once, for 30 days, and only for the address beside it. Who has used this server before signs in as always.')
  for (const { name, email, key } of links) tell(`${name}  ${email}  ${address}/#${new URLSearchParams({ invite: key, email }).toString()}`)
}
async function copyOut({ owner, files }: Place, organisation: string, folder: string): Promise<void> {
  const done = await moveOut({ owner, files, organisation, to: resolve(folder) })
  tell(`${done.name} is in ${resolve(folder)}: ${done.rows} rows and ${done.files} stored files.${done.leftOut === 0 ? '' : ` ${done.leftOut} restricted files are in the bin and stay behind.`} Nobody can open ${done.name} now.`)
  tell(`Send ${archiveFile} and ${keysFile} on two different ways. Only the new server can open the keys. When it has read everything, it shows a receipt. Then use "finish" here. To call it off, use "stay".`)
}
async function move([what, first, second, third]: readonly string[]): Promise<void> {
  if (what === undefined) throw new CannotMove('how', how)
  const here = await placeHere(), { owner, files, outside } = here
  if (what === 'code') { tell((await ownKey(files)).code); return }
  if (what === 'in' && first !== undefined) { await takeIn(here, first); return }
  if (what === 'open' && first !== undefined && second !== undefined && third !== undefined) { await letIn(here, first, second, third); return }
  if (what === 'forget' && first !== undefined) { await forgetMovedIn({ owner, files, organisation: first }); tell('It is gone from this server.'); return }
  if (what === 'out' && first !== undefined && second !== undefined) { await copyOut(here, first, second); return }
  if (what === 'finish' && first !== undefined && second !== undefined) { tell(`It is closed here for good, and is deleted after 30 days. This code opens it on the new server:\n${await finishMove({ owner, outside, organisation: first, receipt: second })}`); return }
  if (what === 'stay' && first !== undefined) { await stayHere(owner, first); tell('It is open here again. The archive is worth nothing now. Delete it.'); return }
  throw new CannotMove('how', how)
}
await move(process.argv.slice(2)).catch((error: unknown) => {
  if (error instanceof CannotMove || error instanceof CannotOpen || error instanceof CannotStart) process.stderr.write(`${error.message}\n`)
  else report(error)
  process.exitCode = 1
})
