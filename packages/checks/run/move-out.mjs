import { join, resolve } from 'node:path'
import { archiveFile, CannotMove, finishMove, keysFile, localFolder, moveOut, startLocalDatabase, stayHere } from '../../server/src/public.ts'

// node packages/checks/run/move-out.mjs <ID of the organisation> [folder]      makes the archive. Nobody can open the organisation from then on
// node packages/checks/run/move-out.mjs <ID of the organisation> --finish <receipt>   closes it here for good, and shows the code that opens it on the new server
// node packages/checks/run/move-out.mjs <ID of the organisation> --stay        opens it here again, as long as it was not finished
const [organisation, second, third] = process.argv.slice(2), say = (text) => { process.stdout.write(`${text}\n`) }
try {
  if (organisation === undefined || organisation.startsWith('--')) throw new CannotMove('Name the ID of the organisation. It is on the page /organisation/move')
  const { owner } = await startLocalDatabase(), files = `${localFolder()}files`
  if (second === '--stay') {
    await stayHere(owner, organisation)
    say('It is open here again. The archive is worth nothing now. Delete it.')
  } else if (second === '--finish') {
    if (third === undefined) throw new CannotMove('Give the receipt that the new server has shown')
    say(`It is closed here for good, and will be deleted after 30 days. This code opens it on the new server:\n${await finishMove({ owner, outsideList: join(files, 'gone.txt'), organisation, receipt: third })}`)
  } else {
    const to = resolve(second ?? `${localFolder()}moves/${organisation}`), done = await moveOut({ owner, files, organisation, to })
    say(`${done.name} is in ${to}: ${done.rows} rows and ${done.files} stored files.${done.leftOut === 0 ? '' : ` ${done.leftOut} locked files are in the bin and stay behind.`} Nobody can open ${done.name} now.`)
    say(`Send ${archiveFile} and ${keysFile} to the new server on two different ways. Only that server can open the keys. When it has read everything, it shows a receipt. Then call this again with --finish <receipt>. To call it off, use --stay.`)
  }
} catch (error) {
  if (!(error instanceof CannotMove)) throw error
  say(error.message)
  process.exitCode = 1
}
