import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import { CannotMove, CannotOpen, forgetMovedIn, localFolder, moveIn, newMoveKey, openMovedIn, startLocalDatabase } from '../../server/src/public.ts'

// node packages/checks/run/move-in.mjs --code                                   shows the code of this server, for the page /organisation/move of the old one
// node packages/checks/run/move-in.mjs <folder with the archive and the keys>   writes the list of people, and after somebody has filled it in, reads everything
// node packages/checks/run/move-in.mjs <folder> --open <ID of the organisation> <code of the old server> [address of this server]
// node packages/checks/run/move-in.mjs --forget <ID of the organisation>        removes what was read, as long as it was never opened
const [first, second, organisation, opening, origin = 'http://localhost:4747'] = process.argv.slice(2), say = (text) => { process.stdout.write(`${text}\n`) }
const keyFile = `${localFolder()}move-key.json`, files = `${localFolder()}files`
const ownKey = async () => {
  const there = await readFile(keyFile, 'utf8').catch((error) => { if (error.code === 'ENOENT') return undefined; throw error })
  if (there !== undefined) return JSON.parse(there)
  const key = newMoveKey()
  await mkdir(localFolder(), { recursive: true })
  await writeFile(keyFile, JSON.stringify(key), { mode: 0o600, flag: 'wx' })
  return key
}
try {
  const { code, privateKey } = await ownKey()
  if (first === '--code') say(code)
  else if (first === undefined) throw new CannotMove('Name the folder with the archive and the keys, or ask for --code')
  else {
    const { owner } = await startLocalDatabase()
    if (first === '--forget') {
      if (second === undefined) throw new CannotMove('Name the ID of the organisation')
      await forgetMovedIn({ owner, files, organisation: second })
      say('It is gone from this server.')
    } else if (second === '--open') {
      if (organisation === undefined || opening === undefined) throw new CannotMove('Give the ID of the organisation and the code that the old server has shown')
      const links = await openMovedIn({ owner, from: resolve(first), organisation, opening, outsideList: join(files, 'gone.txt') })
      say('It is open. Send everybody their own link. It works once, for 30 days, and only with the address beside it. Who has signed in on this server before needs no link.')
      for (const { name, email, key } of links) say(`${name}  ${email}  ${origin}/invite#${key}`)
    } else {
      const done = await moveIn({ owner, files, from: resolve(first), privateKey })
      if (done.waitsFor === 'people') say(`Nothing was read yet. Let an administrator fill in ${done.list}: the address each person signs in with here, or null for who does not come along, and their own name at "approvedBy". Then call this again.`)
      else say(`Everything was read and compared. Nobody can open it yet.${done.stay.length === 0 ? '' : ` Not coming along: ${done.stay.join(', ')}.`}\nGive this receipt to the old server:\n${done.receipt}\nThe ID is ${done.organisation}.`)
    }
  }
} catch (error) {
  if (!(error instanceof CannotMove) && !(error instanceof CannotOpen)) throw error
  say(error.message)
  process.exitCode = 1
}
